"""
batch_curate.py
---------------
Multi-source end-to-end pipeline:

  Sources
  -------
  1. SEC EDGAR   窶・8-K investor presentations (HTML/PDF) from public biotech
  2. ChEMBL      窶・EBI bioassay database (IC50/EC50/Ki/Kd structured data)
  3. PubMed/PMC  窶・Open-access full-text papers (HTML, run through extractor)
  4. bioRxiv     窶・Preprints in pharmacology / drug discovery

  Steps
  -----
  a. Download / fetch from all enabled sources.
  b. Extract characterisation metrics (EC50, IC50, Tm, HIC, SMAC, CEC, KD,
     DAR, SEC, Tmax, Cmax, AUC) plus molecule names from every file.
  c. Merge ChEMBL structured data points with file-extracted points.
  d. Save to output/curated_<timestamp>.xlsx (3 sheets: All Data, By Metric,
     By Molecule).

Usage
-----
    python batch_curate.py                        # all sources, default targets
    python batch_curate.py --target 60            # ~60 EDGAR files
    python batch_curate.py --no-download          # reprocess existing files only
    python batch_curate.py --no-chembl            # skip ChEMBL
    python batch_curate.py --no-pubmed            # skip PubMed/PMC
    python batch_curate.py --no-biorxiv           # skip bioRxiv
    python batch_curate.py --output myfile.xlsx   # custom output path
"""

import argparse
import sys
from datetime import datetime
from pathlib import Path

# 笏笏 Local imports 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏
from edgar_scraper   import fetch_edgar_files
from chembl_scraper  import fetch_chembl_data
from pubmed_scraper  import fetch_pubmed_files
from biorxiv_scraper import fetch_biorxiv_files
from extractor import extract_from_file, DataPoint
from curate import _save_excel

import pandas as pd

DATA_DIR   = Path("data")
OUTPUT_DIR = Path("output")


# 笏笏 Helpers 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏

def _collect_existing_files(data_dir: Path) -> list[Path]:
    """Return all processable files already in data/ (recursive)."""
    WANTED = {".htm", ".html", ".pdf", ".xlsx", ".xls", ".pptx", ".ppt"}
    return [
        p for p in data_dir.rglob("*")
        if p.is_file() and p.suffix.lower() in WANTED
    ]


# 笏笏 Main pipeline 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏

def run(
    target:     int  = 60,
    download:   bool = True,
    use_chembl: bool = True,
    use_pubmed: bool = True,
    use_biorxiv:bool = True,
    chembl_target:  int = 500,
    pubmed_target:  int = 50,
    biorxiv_target: int = 50,
    output_path: Path = None,
):
    OUTPUT_DIR.mkdir(exist_ok=True)

    all_points: list[DataPoint] = []

    # 笏笏 Source A: SEC EDGAR 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏
    if download:
        print("=" * 60)
        print("SOURCE: SEC EDGAR investor presentations")
        print("=" * 60)
        edgar_paths = fetch_edgar_files(DATA_DIR, target=target)
    else:
        edgar_paths = []

    # Collect all files already in data/ (test fixtures, prior downloads)
    all_paths_set: set[Path] = set(p.resolve() for p in edgar_paths)
    for p in _collect_existing_files(DATA_DIR):
        all_paths_set.add(p.resolve())

    file_paths = sorted(all_paths_set)
    if file_paths:
        print(f"\n[batch] Processing {len(file_paths)} file(s) from disk 窶ｦ\n")
        for path in file_paths:
            print(f"  竊・{path.name:<60}  ", end="", flush=True)
            pts = extract_from_file(path)
            print(f"{len(pts)} data point(s)")
            all_points.extend(pts)
    else:
        print("[batch] No disk files found.")

    # 笏笏 Source B: ChEMBL structured bioassay data 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏
    if use_chembl:
        print()
        print("=" * 60)
        print("SOURCE: ChEMBL bioassay database (EBI)")
        print("=" * 60)
        chembl_pts = fetch_chembl_data(target=chembl_target)
        print(f"[chembl] Adding {len(chembl_pts)} structured data points.")
        all_points.extend(chembl_pts)

    # 笏笏 Source C: PubMed Central open-access papers 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏
    if use_pubmed:
        print()
        print("=" * 60)
        print("SOURCE: PubMed Central open-access full-text")
        print("=" * 60)
        pmc_paths = fetch_pubmed_files(DATA_DIR, target=pubmed_target)
        # Already saved to disk 窶・extract from files not yet processed
        already = {p.resolve() for p in file_paths}
        new_pmc = [p for p in pmc_paths if p.resolve() not in already]
        print(f"[pubmed] Extracting from {len(new_pmc)} new article(s) 窶ｦ\n")
        for path in new_pmc:
            print(f"  竊・{path.name:<60}  ", end="", flush=True)
            pts = extract_from_file(path)
            print(f"{len(pts)} data point(s)")
            all_points.extend(pts)

    # 笏笏 Source D: bioRxiv / medRxiv preprints 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏
    if use_biorxiv:
        print()
        print("=" * 60)
        print("SOURCE: bioRxiv / medRxiv preprints")
        print("=" * 60)
        brxiv_paths = fetch_biorxiv_files(DATA_DIR, target=biorxiv_target)
        already_all = (
            {p.resolve() for p in file_paths} |
            {p.resolve() for p in (pmc_paths if use_pubmed else [])}
        )
        new_brxiv = [p for p in brxiv_paths if p.resolve() not in already_all]
        print(f"[biorxiv] Extracting from {len(new_brxiv)} new preprint(s) 窶ｦ\n")
        for path in new_brxiv:
            print(f"  竊・{path.name:<60}  ", end="", flush=True)
            pts = extract_from_file(path)
            print(f"{len(pts)} data point(s)")
            all_points.extend(pts)

    # 笏笏 Collate & save 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏
    if not all_points:
        print("\n[batch] No metrics extracted from any source.")
        return

    df = pd.DataFrame([vars(p) for p in all_points])
    df.columns = ["Source File", "Location", "Molecule", "Metric",
                  "Value", "Unit", "Context"]

    if output_path is None:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = OUTPUT_DIR / f"curated_{ts}.xlsx"

    _save_excel(df, output_path)

    # 笏笏 Summary 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏
    print(f"\n{'='*60}")
    print(f"  Total data points : {len(df)}")
    print(f"  Unique metrics    : {df['Metric'].nunique()}  "
          f"({', '.join(sorted(df['Metric'].unique()))})")
    print(f"  Unique molecules  : {df['Molecule'].nunique()}")
    print(f"  Source files      : {df['Source File'].nunique()}")
    print(f"  Output saved to   : {output_path.resolve()}")
    print(f"{'='*60}\n")

    return df


# 笏笏 CLI 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏

def main():
    parser = argparse.ArgumentParser(
        prog="batch_curate.py",
        description="Multi-source pharma metric curation pipeline.",
    )
    parser.add_argument("--target", type=int, default=60, metavar="N",
                        help="Target EDGAR file count (default: 60).")
    parser.add_argument("--chembl-target", type=int, default=500, metavar="N",
                        help="Max ChEMBL data points (default: 500).")
    parser.add_argument("--pubmed-target", type=int, default=50, metavar="N",
                        help="Target PMC articles to download (default: 50).")
    parser.add_argument("--biorxiv-target", type=int, default=50, metavar="N",
                        help="Target bioRxiv preprints to download (default: 50).")
    parser.add_argument("--no-download",  action="store_true",
                        help="Skip all network downloads; reprocess existing files.")
    parser.add_argument("--no-chembl",   action="store_true",
                        help="Skip ChEMBL source.")
    parser.add_argument("--no-pubmed",   action="store_true",
                        help="Skip PubMed/PMC source.")
    parser.add_argument("--no-biorxiv",  action="store_true",
                        help="Skip bioRxiv/medRxiv source.")
    parser.add_argument("--output", default=None, metavar="PATH",
                        help="Output Excel file path.")
    args = parser.parse_args()

    output_path = Path(args.output) if args.output else None

    run(
        target=args.target,
        download=not args.no_download,
        use_chembl=not args.no_chembl,
        use_pubmed=not args.no_pubmed,
        use_biorxiv=not args.no_biorxiv,
        chembl_target=args.chembl_target,
        pubmed_target=args.pubmed_target,
        biorxiv_target=args.biorxiv_target,
        output_path=output_path,
    )


if __name__ == "__main__":
    main()

