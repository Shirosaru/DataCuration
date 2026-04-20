"""
edgar_scraper.py
----------------
Downloads pharma/biotech investor-presentation files from SEC EDGAR.

Strategy
--------
1.  Query the EDGAR Full-Text Search (EFTS) API for 8-K filings that contain
    drug-characterisation terms (EC50, IC50, Tm, DAR, HIC 窶ｦ) filed by
    biotech/pharma companies (SIC codes 2836, 2834, 8731, 2833, 3841, 3826).
2.  For each hit, build the document URL and download it to data/.
3.  Returns a list of local Paths for the calling pipeline.

Supported file types collected from EDGAR
------------------------------------------
 .htm / .html   窶・HTML-formatted slide presentations (most common on EDGAR)
 .pdf           窶・PDF courtesy copies that some filers attach
 .xlsx / .xls   窶・supplemental data tables (rare but present)
 .pptx / .ppt   窶・raw PowerPoint (very rare on EDGAR, but grabbed if present)

All files are saved to  data/edgar/<ticker_or_cik>/  for traceability.
"""

import re
import time
from pathlib import Path
from urllib.parse import urljoin

import requests
from tqdm import tqdm

# 笏笏 Config 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏
EFTS_BASE   = "https://efts.sec.gov/LATEST/search-index"
EDGAR_BASE  = "https://www.sec.gov/Archives/edgar/data"
TIMEOUT     = (15, 120)
MAX_MB      = 50
PAGE_SIZE   = 50           # hits per EFTS request
MAX_PAGES   = 4            # 4 ﾃ・50 = up to 200 candidates; we stop once 竕･ target
TARGET_FILES = 60          # aim for at least this many unique downloaded files

# Biotech / pharma SIC codes
BIOTECH_SICS = ["2836", "2834", "8731", "2833", "3841", "3826", "8099", "2830"]

# Search terms that strongly indicate drug-characterisation slides
SEARCH_QUERIES = [
    '"EC50" "nM"',
    '"IC50" "nM"',
    '"Tm" "ﾂｰC" "antibody"',
    '"DAR" "ADC"',
    '"HIC" retention',
    '"SMAC" "EC50"',
    '"CEC" "nM"',
    '"KD" "nM" "antibody"',
    '"SEC" purity "mAb"',
]

# Extensions to collect
WANTED_EXTS = {".htm", ".html", ".pdf", ".xlsx", ".xls", ".pptx", ".ppt"}

_HEADERS = {
    "User-Agent": "DataCuration/1.0 research@example.com",
    "Accept":     "application/json",
}


# 笏笏 Helpers 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏

def _efts_search(query: str, from_: int = 0) -> dict:
    """Run one EFTS full-text search page and return the raw JSON."""
    params = {
        "q":         query,
        "forms":     "8-K",
        "dateRange": "custom",
        "startdt":   "2023-01-01",
        "enddt":     "2026-04-01",
        "from":      from_,
        "size":      PAGE_SIZE,
    }
    resp = requests.get(EFTS_BASE, params=params, headers=_HEADERS, timeout=TIMEOUT)
    resp.raise_for_status()
    return resp.json()


def _build_url(cik: str, adsh: str, filename: str) -> str:
    """
    Construct the EDGAR archive URL from CIK, accession number, and filename.
    adsh looks like  0001193125-26-097467  竊・strip dashes for the folder path.
    """
    cik_stripped   = str(int(cik))              # remove leading zeros
    adsh_nodash    = adsh.replace("-", "")
    return f"{EDGAR_BASE}/{cik_stripped}/{adsh_nodash}/{filename}"


def _sanitize_name(name: str) -> str:
    """Make a filesystem-safe string from a company display name."""
    name = re.sub(r"\s*\(.*?\)", "", name).strip()   # remove ticker parentheses
    return re.sub(r"[^\w\-]", "_", name)[:60]


def _download(url: str, dest: Path, session: requests.Session) -> bool:
    """Download *url* 竊・*dest*.  Returns True on success."""
    if dest.exists():
        return True
    dest.parent.mkdir(parents=True, exist_ok=True)
    try:
        with session.get(url, headers=_HEADERS, stream=True, timeout=TIMEOUT) as r:
            if r.status_code == 403:
                return False
            r.raise_for_status()
            length = int(r.headers.get("content-length", 0))
            if length > MAX_MB * 1024 * 1024:
                return False
            with open(dest, "wb") as fh, tqdm(
                desc=dest.name[:50], total=length or None,
                unit="B", unit_scale=True, leave=False
            ) as bar:
                downloaded = 0
                for chunk in r.iter_content(65536):
                    fh.write(chunk)
                    downloaded += len(chunk)
                    bar.update(len(chunk))
                    if downloaded > MAX_MB * 1024 * 1024:
                        dest.unlink(missing_ok=True)
                        return False
    except requests.RequestException:
        dest.unlink(missing_ok=True)
        return False
    return True


# 笏笏 Core 笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏笏

def _hits_to_urls(hits: list[dict]) -> list[dict]:
    """
    Convert EFTS hit objects into dicts with:
      url, company, cik, filename, ext
    Only includes file extensions we want to process.
    """
    records = []
    for hit in hits:
        src      = hit.get("_source", {})
        adsh     = src.get("adsh", "")
        ciks     = src.get("ciks", [])
        names    = src.get("display_names", ["Unknown"])
        file_id  = hit.get("_id", "")           # e.g.  "0001193125-26-097467:spry-ex99_2.htm"
        sics     = src.get("sics", [])

        if not adsh or not ciks or ":" not in file_id:
            continue

        # Filter to biotech SICs
        if not any(s in BIOTECH_SICS for s in sics):
            continue

        filename = file_id.split(":", 1)[1]
        ext = Path(filename).suffix.lower()
        if ext not in WANTED_EXTS:
            continue

        cik = ciks[0]
        url = _build_url(cik, adsh, filename)
        company = _sanitize_name(names[0]) if names else f"CIK_{cik}"

        records.append({
            "url":      url,
            "company":  company,
            "cik":      cik,
            "filename": filename,
            "ext":      ext,
        })
    return records


def fetch_edgar_files(data_dir: Path, target: int = TARGET_FILES) -> list[Path]:
    """
    Search EDGAR for biotech investor-presentation files containing pharma
    characterisation data.  Downloads up to *target* unique files into
    *data_dir*/edgar/<company>/ and returns their local paths.
    """
    data_dir.mkdir(parents=True, exist_ok=True)
    session  = requests.Session()
    seen_urls: set[str] = set()
    local_paths: list[Path] = []

    print(f"\n[edgar] Querying SEC EDGAR EFTS for biotech presentations 窶ｦ")

    for query in SEARCH_QUERIES:
        if len(local_paths) >= target:
            break
        print(f"  Query: {query}")

        for page in range(MAX_PAGES):
            if len(local_paths) >= target:
                break
            try:
                data = _efts_search(query, from_=page * PAGE_SIZE)
            except requests.RequestException as e:
                print(f"    [edgar] EFTS request failed: {e}")
                break

            hits = data.get("hits", {}).get("hits", [])
            if not hits:
                break

            records = _hits_to_urls(hits)
            for rec in records:
                if len(local_paths) >= target:
                    break
                url = rec["url"]
                if url in seen_urls:
                    continue
                seen_urls.add(url)

                dest = data_dir / "edgar" / rec["company"] / rec["filename"]
                ok = _download(url, dest, session)
                if ok:
                    local_paths.append(dest)
                    print(f"    笨・{rec['company']}  竊・ {rec['filename']}")
                else:
                    print(f"    笨・{rec['company']}  竊・ {rec['filename']} (skip)")

            # Be polite to EDGAR servers
            time.sleep(0.5)

    print(f"\n[edgar] Downloaded {len(local_paths)} file(s) from EDGAR.")
    return local_paths

