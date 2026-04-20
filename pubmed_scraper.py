"""
pubmed_scraper.py
-----------------
Downloads open-access full-text articles from PubMed Central (PMC) and
saves them as HTML files in data/pubmed/<pmcid>/ for extraction.

Uses NCBI E-utilities (free; no API key required for ≤3 req/s):
  - esearch → find PMCIDs matching a query
  - efetch  → download full-text XML/HTML

The saved HTML files are then processed by extractor.extract_from_html()
in the normal batch pipeline.
"""

import re
import time
from pathlib import Path
from typing import Optional

import requests
from bs4 import BeautifulSoup

EUTILS_BASE = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils"
PMC_OA_BASE = "https://www.ncbi.nlm.nih.gov/pmc/oai/oai.cgi"   # OAI-PMH XML

# Queries targeting papers that contain pharma/biotech metric data
SEARCH_QUERIES = [
    'EC50 nM antibody pharmacology',
    'IC50 nM kinase inhibitor selectivity',
    'KD nM antibody affinity SPR',
    'Tm thermostability antibody formulation',
    'DAR antibody drug conjugate ADC',
    'HIC retention antibody drug conjugate',
    'SMAC mimetic IAP inhibitor EC50',
    'CEC conjugation efficiency antibody',
    'SEC purity monoclonal antibody',
    'Cmax AUC pharmacokinetics antibody',
    'pIC50 nM PROTAC degrader DC50',
    'EC50 nM bispecific antibody T cell',
    'IC50 selectivity kinase panel nM',
    'binding affinity Kd SPR antibody nM',
    'in vivo efficacy tumor model ADC',
]

MAX_PER_QUERY = 10   # PMC IDs per query (to stay within rate limits)
SLEEP_BETWEEN = 0.35  # seconds between NCBI requests (≤3/s policy)


def _esearch(session: requests.Session, query: str, retmax: int) -> list[str]:
    """Return up to retmax PMCIDs matching *query*."""
    params = {
        "db":      "pmc",
        "term":    query,
        "retmax":  retmax,
        "retmode": "json",
        "usehistory": "n",
    }
    try:
        resp = session.get(f"{EUTILS_BASE}/esearch.fcgi", params=params, timeout=20)
        resp.raise_for_status()
        return resp.json().get("esearchresult", {}).get("idlist", [])
    except Exception as exc:
        print(f"    [pubmed] esearch error: {exc}")
        return []


def _fetch_pmc_xml(session: requests.Session, pmcid: str) -> Optional[str]:
    """
    Fetch the full-text XML of a PMC open-access article via the NCBI efetch API.
    This is the official programmatic endpoint — no CAPTCHA, no browser check.
    Returns the raw XML string (or None on error).
    """
    params = {
        "db":      "pmc",
        "id":      f"PMC{pmcid}",
        "rettype": "full",
        "retmode": "xml",
    }
    try:
        resp = session.get(
            f"{EUTILS_BASE}/efetch.fcgi",
            params=params,
            timeout=40,
        )
        resp.raise_for_status()
        # Check it actually returned article XML (not an error page)
        if "<article" in resp.text and len(resp.text) > 2000:
            return resp.text
        return None
    except Exception as exc:
        print(f"    [pubmed] efetch error PMC{pmcid}: {exc}")
        return None


def _extract_article_title(html: str) -> str:
    """Pull article title from PMC XML or HTML."""
    soup = BeautifulSoup(html, "lxml")
    # XML path: <article-title>...</article-title>
    tag = soup.find("article-title")
    if tag:
        return tag.get_text(strip=True)[:80]
    tag = soup.find("h1", {"class": re.compile(r"content-title", re.I)})
    if tag:
        return tag.get_text(strip=True)[:80]
    tag = soup.find("title")
    if tag:
        return tag.get_text(strip=True)[:80]
    return "article"


def _safe_name(s: str) -> str:
    return re.sub(r'[^\w\-]', '_', s)[:60]


def fetch_pubmed_files(data_dir: Path, target: int = 50) -> list[Path]:
    """
    Download PMC open-access full-text HTML files.

    Parameters
    ----------
    data_dir : root data directory (files saved to data_dir/pubmed/<pmcid>/)
    target   : target number of HTML files to download

    Returns
    -------
    list[Path] — paths to saved HTML files
    """
    print("[pubmed] Searching PubMed Central for pharma/biotech papers …")

    out_dir = data_dir / "pubmed"
    out_dir.mkdir(parents=True, exist_ok=True)

    session = requests.Session()
    session.headers["User-Agent"] = (
        "DataCurationBot/1.0 (research; contact: researcher@example.com)"
    )

    seen_ids:    set[str]  = set()
    saved_paths: list[Path] = []

    for query in SEARCH_QUERIES:
        if len(saved_paths) >= target:
            break

        print(f"  Query: {query!r}")
        ids = _esearch(session, query, MAX_PER_QUERY)
        time.sleep(SLEEP_BETWEEN)

        for pmcid in ids:
            if len(saved_paths) >= target:
                break
            if pmcid in seen_ids:
                continue
            seen_ids.add(pmcid)

            # Destination file
            dest_dir  = out_dir / f"PMC{pmcid}"
            dest_file = dest_dir / f"PMC{pmcid}.html"
            if dest_file.exists():
                print(f"    [skip] PMC{pmcid} already downloaded")
                saved_paths.append(dest_file)
                continue

            html = _fetch_pmc_xml(session, pmcid)
            time.sleep(SLEEP_BETWEEN)

            if html and len(html) > 2000:
                dest_dir.mkdir(parents=True, exist_ok=True)
                # Save as .html so extractor picks it up via extract_from_html()
                dest_file.write_text(html, encoding="utf-8", errors="replace")
                title = _extract_article_title(html)
                print(f"    [ok] PMC{pmcid}  {title[:60]}")
                saved_paths.append(dest_file)
            else:
                print(f"    [--] PMC{pmcid}  (not open-access or empty)")

    print(f"[pubmed] Downloaded {len(saved_paths)} article(s).\n")
    return saved_paths
