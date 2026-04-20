"""
extractor.py
------------
Extracts pharma/biotech characterisation metrics from PowerPoint and Excel files.

Metrics detected:   EC50, IC50, Tm, HIC, SMAC, CEC, KD, DAR, SEC (and more)
Context captured:   molecule/compound name (from table row headers or nearby text)
Output format:      list[DataPoint]  — one entry per discovered value
"""

import re
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

import openpyxl
import pandas as pd
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

# ── DataPoint ─────────────────────────────────────────────────────────────────

@dataclass
class DataPoint:
    source_file: str
    location: str    # e.g. "Slide 3" or "Sheet 'Data' Row 2"
    molecule: str    # molecule/compound name, or "Unknown"
    metric: str      # e.g. "EC50"
    value: str       # e.g. "0.5" or "<1.0"
    unit: str        # e.g. "nM" or ""
    context: str     # surrounding text snippet (for manual verification)


# ── Regex building blocks ─────────────────────────────────────────────────────

_NUM   = r"[<>≤≥]?\s*\d+\.?\d*(?:[eE][+-]?\d+)?"        # numeric value with optional comparator
_CONC  = r"(?:pM|nM|[uμµ]M|mM|mg/L|ng/mL|ng/ml|[uμµ]g/mL|mg/mL)"
_TEMP  = r"(?:°C|°F|°)"
_TIME  = r"(?:min|h(?:r)?)"
_PCT   = r"%"

# Metric patterns: group "value" → numeric string, group "unit" → unit string (may be absent)
METRIC_PATTERNS: dict[str, list[re.Pattern]] = {
    "EC50": [
        re.compile(rf"EC[\s_]?50\s*[=:≤≥<>]?\s*(?P<value>{_NUM})\s*(?P<unit>{_CONC})?", re.I),
    ],
    "IC50": [
        re.compile(rf"IC[\s_]?50\s*[=:≤≥<>]?\s*(?P<value>{_NUM})\s*(?P<unit>{_CONC})?", re.I),
    ],
    "Tm": [
        re.compile(rf"\bTm\b\s*[=:≈]?\s*(?P<value>\d+\.?\d*)\s*(?P<unit>{_TEMP})?", re.I),
        re.compile(rf"(?:melting|onset)\s+temp\w*\s*[=:≈]?\s*(?P<value>\d+\.?\d*)\s*(?P<unit>{_TEMP})?", re.I),
        re.compile(rf"T[\s_]?onset\s*[=:≈]?\s*(?P<value>\d+\.?\d*)\s*(?P<unit>{_TEMP})?", re.I),
    ],
    "HIC": [
        re.compile(rf"\bHIC(?:\s*RT)?\s*[=:]?\s*(?P<value>\d+\.?\d*)\s*(?P<unit>{_TIME})?", re.I),
        re.compile(rf"HIC\s+retention\s+time\s*[=:]?\s*(?P<value>\d+\.?\d*)\s*(?P<unit>{_TIME})?", re.I),
    ],
    "SMAC": [
        re.compile(rf"\bSMAC\s*[=:≤≥<>]?\s*(?P<value>{_NUM})\s*(?P<unit>{_CONC}|{_PCT})?", re.I),
    ],
    "CEC": [
        re.compile(rf"\bCEC\s*[=:≤≥<>]?\s*(?P<value>{_NUM})\s*(?P<unit>{_CONC}|{_PCT}|{_TIME})?", re.I),
    ],
    "KD": [
        re.compile(rf"\bK[Dd]\b\s*[=:]?\s*(?P<value>{_NUM})\s*(?P<unit>{_CONC})?", re.I),
    ],
    "DAR": [
        re.compile(r"\bDAR\b\s*[=:]?\s*(?P<value>\d+\.?\d*)", re.I),
    ],
    "SEC": [
        re.compile(rf"\bSEC(?:\s*(?:purity|monomer|main\s+peak))?\s*[=:]?\s*(?P<value>\d+\.?\d*)\s*(?P<unit>{_PCT})?", re.I),
    ],
    "Tmax": [
        re.compile(rf"\bT[\s_]?max\b\s*[=:]?\s*(?P<value>\d+\.?\d*)\s*(?P<unit>{_TIME}|d(?:ay)?s?)?", re.I),
    ],
    "Cmax": [
        re.compile(rf"\bC[\s_]?max\b\s*[=:]?\s*(?P<value>{_NUM})\s*(?P<unit>{_CONC})?", re.I),
    ],
    "AUC": [
        re.compile(rf"\bAUC\b\s*[=:]?\s*(?P<value>{_NUM})\s*(?P<unit>[^\s,;)]*)?", re.I),
    ],
}

# ── Header → metric / molecule mapping ───────────────────────────────────────

# Keywords that suggest a column header is a metric
HEADER_TO_METRIC: dict[str, str] = {
    "ec50": "EC50", "ic50": "IC50",
    "tm": "Tm", "melting": "Tm", "tonset": "Tm",
    "hic": "HIC",
    "smac": "SMAC",
    "cec": "CEC",
    "kd": "KD", "koff": "KD", "kon": "KD",
    "dar": "DAR",
    "sec": "SEC",
    "tmax": "Tmax",
    "cmax": "Cmax",
    "auc": "AUC",
}

# Keywords that suggest a column contains molecule/compound names
MOLECULE_HEADER_KEYWORDS = {
    "name", "compound", "molecule", "drug", "antibody", "mab", "biologic",
    "candidate", "sample", "construct", "protein", "id", "analyte", "entity",
}

# Molecule name patterns
_MOL_PAT = re.compile(
    r"\b(?:"
    r"[A-Z][a-z]+-?\d+[A-Za-z]?"               # Compound-1, Drug-1A
    r"|[A-Z]{2,6}-?\d{1,4}[A-Za-z]?"            # ADC-001, XYZ-123
    r"|\w+(?:mab|zumab|ximab|lumab|tumab)\b"     # biologics INN
    r"|\w+(?:nib|tinib|rafenib|ciclib)\b"         # small molecule INN
    r"|(?:Compound|Molecule|Drug|mAb|ADC|BsAb|Construct)\s+\d+[A-Za-z]?"
    r"|anti-\w+"
    r")",
    re.IGNORECASE,
)


# ── Helper functions ──────────────────────────────────────────────────────────

def _get_value_unit(m: re.Match) -> tuple[str, str]:
    """Safely extract (value, unit) from a named-group regex match."""
    try:
        value = (m.group("value") or "").strip()
    except IndexError:
        value = ""
    try:
        unit = (m.group("unit") or "").strip()
    except IndexError:
        unit = ""
    return value, unit


def _unit_from_header(header: str) -> str:
    """Pull unit string from parentheses in a column header, e.g. 'EC50 (nM)' → 'nM'."""
    m = re.search(r"\(([^)]+)\)", header)
    return m.group(1).strip() if m else ""


def _metric_from_header(header: str) -> Optional[str]:
    """Return the metric name if the column header contains a known metric keyword."""
    h = header.lower()
    for key, metric in HEADER_TO_METRIC.items():
        # Whole-word match to avoid false positives (e.g. "hic" inside "vehicle")
        if re.search(rf"\b{re.escape(key)}\b", h):
            return metric
    return None


def _is_molecule_col(header: str) -> bool:
    h = header.lower()
    return any(kw in h for kw in MOLECULE_HEADER_KEYWORDS)


def _molecule_from_text(text: str) -> str:
    m = _MOL_PAT.search(text)
    return m.group(0).strip() if m else ""


def _is_empty_cell(val: str) -> bool:
    return val.strip() in {"", "-", "—", "N/A", "n/a", "ND", "n.d.", "NA", "na", "TBD"}


# ── Table extraction ──────────────────────────────────────────────────────────

def _process_table(
    headers: list[str],
    rows: list[list[str]],
    source_file: str,
    location: str,
) -> list[DataPoint]:
    """
    Extract DataPoints from a table.

    Handles two orientations:
      Pattern A (standard)   — metric names in the header row, molecule names in column 0
      Pattern B (transposed) — metric names in column 0, molecule names in the header row
    """
    points: list[DataPoint] = []
    if not headers or not rows:
        return points

    # ── Pattern A ────────────────────────────────────────────────────────────
    metric_cols: dict[int, tuple[str, str]] = {}   # col_idx → (metric, unit)
    mol_col: Optional[int] = None

    for col_idx, hdr in enumerate(headers):
        metric = _metric_from_header(hdr)
        if metric:
            unit = _unit_from_header(hdr)
            metric_cols[col_idx] = (metric, unit)
        elif _is_molecule_col(hdr) and mol_col is None:
            mol_col = col_idx

    # Default: first column is molecule if no explicit molecule header found
    if mol_col is None and metric_cols:
        mol_col = 0

    if metric_cols:
        for row in rows:
            mol_val = (row[mol_col].strip() if mol_col is not None and mol_col < len(row) else "") or "Unknown"
            # If the molecule cell itself looks like a number, fall back to Unknown
            if re.fullmatch(r"[\d.,eE+\-<>≤≥%\s]+", mol_val):
                mol_val = "Unknown"
            for col_idx, (metric, unit) in metric_cols.items():
                if col_idx < len(row):
                    raw_val = row[col_idx].strip()
                    if _is_empty_cell(raw_val):
                        continue
                    # If the cell already contains a unit, parse it out
                    cell_unit = unit
                    if not cell_unit:
                        um = re.search(rf"({_CONC}|{_TEMP}|{_TIME}|{_PCT})", raw_val)
                        if um:
                            cell_unit = um.group(1)
                    points.append(DataPoint(
                        source_file=source_file,
                        location=location,
                        molecule=mol_val,
                        metric=metric,
                        value=re.sub(rf"\s*(?:{_CONC}|{_TEMP}|{_TIME}|{_PCT})", "", raw_val).strip(),
                        unit=cell_unit,
                        context=f"Table col '{headers[col_idx]}'",
                    ))
        return points

    # ── Pattern B (transposed) ───────────────────────────────────────────────
    # First column has metric names, first row (=headers) has molecule names
    molecules = [h.strip() for h in headers[1:] if h.strip()]
    for row in rows:
        if not row:
            continue
        row_header = row[0].strip()
        metric = _metric_from_header(row_header)
        if not metric:
            continue
        unit = _unit_from_header(row_header)
        for mol_idx, molecule in enumerate(molecules):
            val_idx = mol_idx + 1
            if val_idx < len(row):
                raw_val = row[val_idx].strip()
                if _is_empty_cell(raw_val):
                    continue
                points.append(DataPoint(
                    source_file=source_file,
                    location=location,
                    molecule=molecule or "Unknown",
                    metric=metric,
                    value=re.sub(rf"\s*(?:{_CONC}|{_TEMP}|{_TIME}|{_PCT})", "", raw_val).strip(),
                    unit=unit,
                    context=f"Transposed table row '{row_header}'",
                ))

    return points


# ── Text scanning ─────────────────────────────────────────────────────────────

def _search_metrics_in_text(
    text: str,
    source_file: str,
    location: str,
) -> list[DataPoint]:
    """Apply all metric regex patterns to a block of text."""
    points: list[DataPoint] = []
    lines = text.splitlines()

    for line_idx, line in enumerate(lines):
        for metric_name, patterns in METRIC_PATTERNS.items():
            for pattern in patterns:
                for m in pattern.finditer(line):
                    value, unit = _get_value_unit(m)
                    if not value:
                        continue

                    # Context window: 2 lines before + current + 2 lines after
                    ctx_start = max(0, line_idx - 2)
                    ctx_end = min(len(lines), line_idx + 3)
                    ctx_lines = [l.strip() for l in lines[ctx_start:ctx_end] if l.strip()]
                    context = " | ".join(ctx_lines)

                    molecule = _molecule_from_text(context) or "Unknown"

                    points.append(DataPoint(
                        source_file=source_file,
                        location=location,
                        molecule=molecule,
                        metric=metric_name,
                        value=value,
                        unit=unit,
                        context=context[:300],
                    ))

    return points


# ── PPTX extractor ────────────────────────────────────────────────────────────

def _flatten_shapes(shape):
    """Yield all leaf shapes, recursing into groups."""
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        for child in shape.shapes:
            yield from _flatten_shapes(child)
    else:
        yield shape


def extract_from_pptx(filepath: Path) -> list[DataPoint]:
    """Extract all metric DataPoints from a PowerPoint file (.pptx)."""
    points: list[DataPoint] = []
    source = filepath.name

    try:
        prs = Presentation(str(filepath))
    except Exception as exc:
        print(f"[extractor] Cannot open {source}: {exc}")
        return points

    for slide_idx, slide in enumerate(prs.slides):
        location = f"Slide {slide_idx + 1}"
        slide_texts: list[str] = []
        table_value_keys: set[tuple] = set()   # dedup key: (location, metric, value)

        for shape in slide.shapes:
            for leaf in _flatten_shapes(shape):
                # ── Table shape ──────────────────────────────────────────────
                if leaf.has_table:
                    tbl = leaf.table
                    if not tbl.rows:
                        continue
                    headers = [cell.text.strip() for cell in tbl.rows[0].cells]
                    rows = [
                        [cell.text.strip() for cell in row.cells]
                        for row in list(tbl.rows)[1:]
                    ]
                    tbl_pts = _process_table(headers, rows, source, location)
                    for dp in tbl_pts:
                        key = (dp.location, dp.metric, dp.value)
                        if key not in table_value_keys:
                            table_value_keys.add(key)
                            points.append(dp)
                    # Also feed table text to regex scan (catches values in cells
                    # that don't align to a recognised header pattern)
                    slide_texts.append(
                        "\n".join(
                            " | ".join(c.text.strip() for c in row.cells)
                            for row in tbl.rows
                        )
                    )
                    continue

                # ── Text frame ───────────────────────────────────────────────
                if leaf.has_text_frame:
                    text = leaf.text_frame.text.strip()
                    if text:
                        slide_texts.append(text)

        # Regex scan on all slide text combined (dedup against table points)
        full_text = "\n".join(slide_texts)
        if full_text:
            for dp in _search_metrics_in_text(full_text, source, location):
                key = (dp.location, dp.metric, dp.value)
                if key not in table_value_keys:
                    table_value_keys.add(key)
                    points.append(dp)

    return points


# ── XLSX extractor ────────────────────────────────────────────────────────────

def extract_from_xlsx(filepath: Path) -> list[DataPoint]:
    """Extract all metric DataPoints from an Excel file (.xlsx / .xls)."""
    points: list[DataPoint] = []
    source = filepath.name

    # openpyxl for .xlsx; pandas/xlrd for legacy .xls
    ext = filepath.suffix.lower()
    try:
        if ext == ".xls":
            wb_data: dict[str, pd.DataFrame] = pd.read_excel(
                str(filepath), sheet_name=None, header=None, dtype=str
            )
            sheets: dict[str, list[list[str]]] = {}
            for sname, df in wb_data.items():
                sheets[sname] = df.fillna("").values.tolist()
        else:
            wb = openpyxl.load_workbook(str(filepath), data_only=True, read_only=True)
            sheets = {}
            for sname in wb.sheetnames:
                ws = wb[sname]
                sheets[sname] = [
                    [str(c.value).strip() if c.value is not None else "" for c in row]
                    for row in ws.iter_rows()
                ]
            wb.close()
    except Exception as exc:
        print(f"[extractor] Cannot open {source}: {exc}")
        return points

    for sheet_name, all_rows in sheets.items():
        if not all_rows:
            continue
        loc_prefix = f"Sheet '{sheet_name}'"
        seen_keys: set[tuple] = set()

        # ── Find header row containing metric keywords ─────────────────────
        header_row_idx: Optional[int] = None
        for row_idx, row in enumerate(all_rows[:30]):
            row_text = " ".join(str(c) for c in row).lower()
            if any(re.search(rf"\b{re.escape(k)}\b", row_text) for k in HEADER_TO_METRIC):
                header_row_idx = row_idx
                break

        if header_row_idx is not None:
            headers = [str(c) for c in all_rows[header_row_idx]]
            data_rows = [[str(c) for c in r] for r in all_rows[header_row_idx + 1:]]
            location = f"{loc_prefix} Row {header_row_idx + 1}"
            for dp in _process_table(headers, data_rows, source, location):
                key = (dp.location, dp.metric, dp.value)
                if key not in seen_keys:
                    seen_keys.add(key)
                    points.append(dp)

        # ── Regex scan across all cell text (catches unstructured values) ──
        all_text = "\n".join(" | ".join(str(c) for c in row) for row in all_rows)
        for dp in _search_metrics_in_text(all_text, source, loc_prefix):
            key = (dp.location, dp.metric, dp.value)
            if key not in seen_keys:
                seen_keys.add(key)
                points.append(dp)

    return points


# ── HTML extractor ────────────────────────────────────────────────────────────

def extract_from_html(filepath: Path) -> list[DataPoint]:
    """
    Extract metric DataPoints from an HTML file (e.g. EDGAR 8-K presentations).
    Handles <table> elements as structured tables; remaining text is regex-scanned.
    """
    try:
        from bs4 import BeautifulSoup
    except ImportError:
        print("[extractor] beautifulsoup4 not installed; cannot parse HTML.")
        return []

    points: list[DataPoint] = []
    source = filepath.name

    try:
        raw = filepath.read_bytes()
        # Detect encoding from meta tag or fall back to utf-8
        for enc in ("utf-8", "latin-1", "cp1252"):
            try:
                html_text = raw.decode(enc, errors="strict")
                break
            except UnicodeDecodeError:
                html_text = raw.decode("utf-8", errors="replace")
    except Exception as exc:
        print(f"[extractor] Cannot read {source}: {exc}")
        return points

    soup = BeautifulSoup(html_text, "lxml")

    # ── Strip scripts / style ────────────────────────────────────────────────
    for tag in soup(["script", "style"]):
        tag.decompose()

    seen_keys: set[tuple] = set()
    table_idx = 0

    # ── Parse HTML tables ────────────────────────────────────────────────────
    for table in soup.find_all("table"):
        table_idx += 1
        location = f"HTML Table {table_idx}"
        trows = table.find_all("tr")
        if not trows:
            continue

        def row_cells(tr) -> list[str]:
            return [td.get_text(" ", strip=True) for td in tr.find_all(["td", "th"])]

        all_rows_raw = [row_cells(tr) for tr in trows if row_cells(tr)]
        if not all_rows_raw:
            continue

        headers = all_rows_raw[0]
        data_rows = all_rows_raw[1:]
        for dp in _process_table(headers, data_rows, source, location):
            key = (dp.location, dp.metric, dp.value)
            if key not in seen_keys:
                seen_keys.add(key)
                points.append(dp)

    # ── Regex scan on all visible text ───────────────────────────────────────
    full_text = soup.get_text(separator="\n")
    for dp in _search_metrics_in_text(full_text, source, "HTML text"):
        key = (dp.location, dp.metric, dp.value)
        if key not in seen_keys:
            seen_keys.add(key)
            points.append(dp)

    return points


# ── PDF extractor ─────────────────────────────────────────────────────────────

def extract_from_pdf(filepath: Path) -> list[DataPoint]:
    """
    Extract metric DataPoints from a PDF file using pdfplumber.
    Falls back to PyMuPDF (fitz) if pdfplumber is unavailable.
    """
    source = filepath.name
    points: list[DataPoint] = []
    seen_keys: set[tuple] = set()

    # ── Try pdfplumber first ─────────────────────────────────────────────────
    try:
        import pdfplumber
        with pdfplumber.open(str(filepath)) as pdf:
            for page_idx, page in enumerate(pdf.pages):
                location = f"PDF Page {page_idx + 1}"

                # Tables
                for tbl in (page.extract_tables() or []):
                    if not tbl or not tbl[0]:
                        continue
                    headers = [str(c or "").strip() for c in tbl[0]]
                    data_rows = [[str(c or "").strip() for c in row] for row in tbl[1:]]
                    for dp in _process_table(headers, data_rows, source, location):
                        key = (dp.location, dp.metric, dp.value)
                        if key not in seen_keys:
                            seen_keys.add(key)
                            points.append(dp)

                # Full page text
                text = page.extract_text() or ""
                for dp in _search_metrics_in_text(text, source, location):
                    key = (dp.location, dp.metric, dp.value)
                    if key not in seen_keys:
                        seen_keys.add(key)
                        points.append(dp)
        return points
    except ImportError:
        pass
    except Exception as exc:
        print(f"[extractor] pdfplumber error on {source}: {exc}")

    # ── Fallback: PyMuPDF ────────────────────────────────────────────────────
    try:
        import fitz  # PyMuPDF
        doc = fitz.open(str(filepath))
        for page_idx in range(len(doc)):
            location = f"PDF Page {page_idx + 1}"
            text = doc[page_idx].get_text()
            for dp in _search_metrics_in_text(text, source, location):
                key = (dp.location, dp.metric, dp.value)
                if key not in seen_keys:
                    seen_keys.add(key)
                    points.append(dp)
        doc.close()
        return points
    except ImportError:
        print(f"[extractor] No PDF library available. Install pdfplumber: pip install pdfplumber")
    except Exception as exc:
        print(f"[extractor] PDF error on {source}: {exc}")

    return points


# ── Dispatcher ────────────────────────────────────────────────────────────────

def extract_from_file(filepath: Path) -> list[DataPoint]:
    """Dispatch to the correct extractor based on file extension."""
    ext = filepath.suffix.lower()
    if ext == ".pptx":
        return extract_from_pptx(filepath)
    elif ext == ".ppt":
        print(f"[extractor] Legacy .ppt format is not supported: {filepath.name}. "
              "Please convert to .pptx first.")
        return []
    elif ext in (".xlsx", ".xls"):
        return extract_from_xlsx(filepath)
    elif ext in (".htm", ".html"):
        return extract_from_html(filepath)
    elif ext == ".pdf":
        return extract_from_pdf(filepath)
    else:
        print(f"[extractor] Unsupported file type: {filepath.name}")
        return []
