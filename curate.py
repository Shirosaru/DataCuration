"""
curate.py
---------
Main orchestrator for the pharma/biotech data curation pipeline.

Reads PPTX and Excel files (from local disk, directories, or downloaded from
investor-relations pages), extracts characterisation metrics, and writes a
formatted Excel workbook.

Usage examples
--------------
# Download from an IR page and curate:
    python curate.py --url https://www.company.com/investors/presentations

# Curate a local file:
    python curate.py --file path/to/deck.pptx

# Curate all files in a folder:
    python curate.py --dir path/to/slides/

# Mix sources and specify output path:
    python curate.py --url URL --file file.xlsx --dir ./extra --output my_results.xlsx

Extracted metrics (customisable in extractor.py):
    EC50, IC50, Tm, HIC, SMAC, CEC, KD, DAR, SEC, Tmax, Cmax, AUC
"""

import argparse
import sys
from datetime import datetime
from pathlib import Path

from typing import Optional

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from extractor import DataPoint, extract_from_file
from scraper import download_from_url

# 笏笏 Directories 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏
DOWNLOAD_DIR = Path("data")
OUTPUT_DIR = Path("output")

# 笏笏 Excel formatting helpers 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏

_HEADER_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
_HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
_ALT_FILL = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=False)
_WRAP = Alignment(wrap_text=True, vertical="top")

_COL_WIDTHS = {
    "Source File": 30,
    "Location":    14,
    "Molecule":    22,
    "Metric":      10,
    "Value":       12,
    "Unit":        10,
    "Context":     60,
}


def _save_excel(df: pd.DataFrame, path: Path) -> None:
    """Write *df* to a nicely formatted Excel workbook at *path*."""
    path.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(str(path), engine="openpyxl") as writer:
        # 笏笏 Sheet 1: All Data 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏
        df.to_excel(writer, index=False, sheet_name="All Data")
        ws = writer.sheets["All Data"]

        # Header styling
        for cell in ws[1]:
            cell.font = _HEADER_FONT
            cell.fill = _HEADER_FILL
            cell.alignment = _CENTER

        # Column widths
        for col_idx, col_name in enumerate(df.columns, 1):
            col_letter = get_column_letter(col_idx)
            width = _COL_WIDTHS.get(col_name, 20)
            ws.column_dimensions[col_letter].width = width

        # Alternating row fill + wrap for Context column
        ctx_col_idx = list(df.columns).index("Context") + 1 if "Context" in df.columns else None
        for row_idx in range(2, ws.max_row + 1):
            fill = _ALT_FILL if row_idx % 2 == 0 else None
            for cell in ws[row_idx]:
                if fill:
                    cell.fill = fill
                if ctx_col_idx and cell.column == ctx_col_idx:
                    cell.alignment = _WRAP
                else:
                    cell.alignment = Alignment(vertical="center")

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        ws.row_dimensions[1].height = 20

        # 笏笏 Sheet 2: Pivot by Metric 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏
        if not df.empty:
            pivot = (
                df.groupby(["Metric", "Molecule", "Value", "Unit", "Source File", "Location"])
                .size()
                .reset_index(name="Count")
                .drop(columns="Count")
                .sort_values(["Metric", "Molecule"])
            )
            pivot.to_excel(writer, index=False, sheet_name="By Metric")
            _style_header(writer.sheets["By Metric"])

        # 笏笏 Sheet 3: Pivot by Molecule 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏
        if not df.empty:
            by_mol = (
                df.groupby(["Molecule", "Metric", "Value", "Unit", "Source File", "Location"])
                .size()
                .reset_index(name="Count")
                .drop(columns="Count")
                .sort_values(["Molecule", "Metric"])
            )
            by_mol.to_excel(writer, index=False, sheet_name="By Molecule")
            _style_header(writer.sheets["By Molecule"])


def _style_header(ws) -> None:
    """Apply header styling to a worksheet."""
    for cell in ws[1]:
        cell.font = _HEADER_FONT
        cell.fill = _HEADER_FILL
        cell.alignment = _CENTER
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    # Auto-size columns (heuristic)
    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=10)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 50)


# 笏笏 Core pipeline 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏

def curate(
    urls: Optional[list] = None,
    files: Optional[list] = None,
    dirs: Optional[list] = None,
    output_path: Optional[Path] = None,
) -> pd.DataFrame:
    """
    Run the full curation pipeline.

    Parameters
    ----------
    urls        : IR page URLs to scrape for PPTX/XLSX files
    files       : Local PPTX or XLSX file paths
    dirs        : Directories containing PPTX/XLSX files (non-recursive)
    output_path : Destination Excel file; auto-named if None

    Returns
    -------
    DataFrame with columns: Source File, Location, Molecule, Metric, Value, Unit, Context
    """
    all_paths: list[Path] = []

    # 笏笏 Collect from URLs 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏
    for url in (urls or []):
        downloaded = download_from_url(url.strip(), DOWNLOAD_DIR)
        all_paths.extend(downloaded)

    # 笏笏 Collect local files 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏
    for f in (files or []):
        p = Path(f)
        if p.is_file():
            all_paths.append(p)
        else:
            print(f"[curate] File not found: {f}")

    # 笏笏 Collect files from directories 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏
    for d in (dirs or []):
        dp = Path(d)
        if dp.is_dir():
            for ext in ("*.pptx", "*.ppt", "*.xlsx", "*.xls"):
                all_paths.extend(dp.glob(ext))
        else:
            print(f"[curate] Directory not found: {d}")

    if not all_paths:
        print("[curate] No files to process. Provide --url, --file, or --dir.")
        return pd.DataFrame()

    # Deduplicate while preserving order
    seen: set[Path] = set()
    unique_paths: list[Path] = []
    for p in all_paths:
        rp = p.resolve()
        if rp not in seen:
            seen.add(rp)
            unique_paths.append(p)

    print(f"\n[curate] Processing {len(unique_paths)} file(s)窶ｦ\n")

    # 笏笏 Extract 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏
    all_points: list[DataPoint] = []
    for path in unique_paths:
        print(f"  竊・{path.name}")
        pts = extract_from_file(path)
        all_points.extend(pts)
        print(f"     {len(pts)} data point(s) found")

    if not all_points:
        print("\n[curate] No metric values were extracted from the provided files.")
        return pd.DataFrame()

    df = pd.DataFrame([vars(p) for p in all_points])
    df.columns = ["Source File", "Location", "Molecule", "Metric", "Value", "Unit", "Context"]

    # 笏笏 Save 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏
    if output_path is None:
        OUTPUT_DIR.mkdir(exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = OUTPUT_DIR / f"curated_data_{ts}.xlsx"

    _save_excel(df, output_path)
    print(f"\n[curate] {len(df)} data point(s) saved 竊・{output_path.resolve()}")
    return df


# 笏笏 CLI 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏

def main() -> None:
    parser = argparse.ArgumentParser(
        prog="curate.py",
        description=(
            "Curate pharma/biotech characterisation data "
            "(EC50, IC50, Tm, HIC, SMAC, CEC, KD, DAR, SEC, 窶ｦ) "
            "from PowerPoint and Excel files."
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python curate.py --url https://company.com/investors
  python curate.py --file deck.pptx --file data.xlsx
  python curate.py --dir ./slides --output results/q1.xlsx
  python curate.py --url URL --dir ./local_slides
""",
    )
    parser.add_argument(
        "--url", action="append", metavar="URL", dest="urls",
        help="Investor-relations page to scrape for PPTX/XLSX (repeatable).",
    )
    parser.add_argument(
        "--file", action="append", metavar="FILE", dest="files",
        help="Local PPTX or XLSX file to process (repeatable).",
    )
    parser.add_argument(
        "--dir", action="append", metavar="DIR", dest="dirs",
        help="Folder containing PPTX/XLSX files to process (repeatable).",
    )
    parser.add_argument(
        "--output", metavar="OUTPUT", default=None,
        help="Output Excel path (default: output/curated_data_<timestamp>.xlsx).",
    )

    args = parser.parse_args()

    if not any([args.urls, args.files, args.dirs]):
        parser.print_help()
        sys.exit(1)

    output_path = Path(args.output) if args.output else None
    curate(
        urls=args.urls or [],
        files=args.files or [],
        dirs=args.dirs or [],
        output_path=output_path,
    )


if __name__ == "__main__":
    main()

