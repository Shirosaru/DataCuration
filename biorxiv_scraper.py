"""
biorxiv_scraper.py
------------------
Downloads bioRxiv / medRxiv preprints as HTML for metric extraction.

Uses the official bioRxiv/medRxiv Content API:
  https://api.biorxiv.org/details/{server}/{interval}/{cursor}

Filters for pharmacology / drug discovery preprints by keyword search
in title + abstract.  Full HTML is fetched from the bioRxiv article page
and saved to data/biorxiv/<doi_slug>/ for processing by extractor.py.
"""

import re
import time
from pathlib import Path
from typing import Optional

import requests
from bs4 import BeautifulSoup

BIORXIV_API  = "https://api.biorxiv.org/details"
BIORXIV_HTML = "https://www.biorxiv.org/content"
MEDRXIV_HTML = "https://www.medrxiv.org/content"

# Keywords to keep a preprint (checked against title + abstract, case-insensitive)
# Using word-boundary anchors to avoid false positives (e.g. "ki" in "skin")
import re as _re
_KEEP_RE = _re.compile(
    r'\b(?:EC50|IC50|Ki|Kd|KD|Tm|HIC|'
    r'antibody|monoclonal|bispecific|ADC|PROTAC|'
    r'inhibitor|kinase|affinity|potency|'
    r'pharmacokinetic|Cmax|AUC|half.life|'
    r'drug conjugate|DAR|SEC|aggregation)\b',
    _re.IGNORECASE,
)

# Date range: pull recent preprints (last ~2 years)
START_DATE = "2023-01-01"
END_DATE   = "2025-12-31"
PAGE_SIZE  = 100   # max per API call

SLEEP = 0.5   # seconds between requests


def _slug(doi: str) -> str:
    """Convert DOI to a filesystem-safe slug."""
    return re.sub(r'[^\w\-]', '_', doi)[:80]


def _is_relevant(item: dict) -> bool:
    """Return True if title+abstract match at least one pharma keyword (word-boundary)."""
    text = (
        (item.get("title") or "") + " " +
        (item.get("abstract") or "")
    )
    return bool(_KEEP_RE.search(text))


def _fetch_html(session: requests.Session, doi: str, server: str) -> Optional[str]:
    """
    Fetch the article's full HTML from bioRxiv/medRxiv.
    The canonical URL is  https://www.biorxiv.org/content/<doi>v<version>
    We fetch the latest version by appending 'v1' and following redirects.
    """
    base = BIORXIV_HTML if server == "biorxiv" else MEDRXIV_HTML
    # Try v1, v2 … up to v5
    for v in range(1, 6):
        url = f"{base}/{doi}v{v}"
        try:
            resp = session.get(url, timeout=30, allow_redirects=True)
            if resp.status_code == 200 and len(resp.text) > 3000:
                return resp.text
            if resp.status_code == 404:
                continue
        except Exception:
            pass
    return None


def _extract_title(html: str) -> str:
    soup = BeautifulSoup(html, "lxml")
    tag = (soup.find("h1", {"class": re.compile(r"highwire-cite-title", re.I)})
           or soup.find("h1"))
    return tag.get_text(strip=True)[:80] if tag else "preprint"


def fetch_biorxiv_files(data_dir: Path, target: int = 50) -> list[Path]:
    """
    Download relevant bioRxiv/medRxiv preprint HTML files.

    Parameters
    ----------
    data_dir : root data directory (files saved to data_dir/biorxiv/<slug>/)
    target   : approximate number of HTML files to save

    Returns
    -------
    list[Path]
    """
    print("[biorxiv] Searching bioRxiv/medRxiv for pharma preprints …")

    out_dir = data_dir / "biorxiv"
    out_dir.mkdir(parents=True, exist_ok=True)

    session = requests.Session()
    session.headers["User-Agent"] = (
        "DataCurationBot/1.0 (research; contact: researcher@example.com)"
    )

    # Collect any files already on disk from prior runs
    saved: list[Path] = list(out_dir.glob("*/*.html"))
    if len(saved) >= target:
        print(f"[biorxiv] {len(saved)} preprint(s) already on disk — skipping API.")
        return saved[:target]

    for server in ("biorxiv", "medrxiv"):
        if len(saved) >= target:
            break

        cursor = 0
        print(f"  Server: {server}")

        while len(saved) < target:
            url = f"{BIORXIV_API}/{server}/{START_DATE}/{END_DATE}/{cursor}"
            try:
                resp = session.get(url, timeout=30)
                resp.raise_for_status()
                payload = resp.json()
            except Exception as exc:
                print(f"    [biorxiv] API error: {exc}")
                break

            items = payload.get("collection", [])
            if not items:
                break

            for item in items:
                if len(saved) >= target:
                    break
                if not _is_relevant(item):
                    continue

                doi    = item.get("doi", "")
                if not doi:
                    continue

                slug      = _slug(doi)
                dest_dir  = out_dir / slug
                dest_file = dest_dir / f"{slug}.html"

                if dest_file.exists():
                    print(f"    [skip] {doi}")
                    saved.append(dest_file)
                    continue

                html = _fetch_html(session, doi, server)
                time.sleep(SLEEP)

                if html:
                    dest_dir.mkdir(parents=True, exist_ok=True)
                    dest_file.write_text(html, encoding="utf-8", errors="replace")
                    title = _extract_title(html)
                    print(f"    [ok] {doi[:50]}  {title[:40]}")
                    saved.append(dest_file)
                else:
                    print(f"    [--] {doi[:50]}  (unavailable)")

            # Next page
            total   = int(payload.get("messages", [{}])[0].get("total", 0)) if payload.get("messages") else 0
            cursor += PAGE_SIZE
            if cursor >= total or total == 0:
                break

            time.sleep(SLEEP)

    print(f"[biorxiv] Downloaded {len(saved)} preprint(s).\n")
    return saved
