"""
scraper.py
----------
Downloads PPTX and XLSX files from pharma/biotech investor relations pages.

Usage (as module):
    from scraper import download_from_url
    paths = download_from_url("https://company.com/investors", dest_dir=Path("downloads"))
"""

import re
import os
from pathlib import Path
from urllib.parse import urljoin, urlparse

from typing import Optional

import requests
from bs4 import BeautifulSoup
from tqdm import tqdm

# ── Constants ──────────────────────────────────────────────────────────────────
SUPPORTED_EXTENSIONS = {".pptx", ".ppt", ".xlsx", ".xls"}
MAX_FILE_SIZE_MB = 200  # safety cap; skip files larger than this
TIMEOUT_CONNECT = 15    # seconds
TIMEOUT_READ = 120

_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
}

# Allowed URL schemes to prevent SSRF against loopback / internal ranges
_ALLOWED_SCHEMES = {"http", "https"}


def _is_safe_url(url: str) -> bool:
    """Reject non-http/https URLs and loopback addresses."""
    try:
        p = urlparse(url)
    except Exception:
        return False
    if p.scheme not in _ALLOWED_SCHEMES:
        return False
    host = p.hostname or ""
    # Block loopback and link-local
    blocked_hosts = {"localhost", "127.0.0.1", "::1", "0.0.0.0"}
    if host in blocked_hosts:
        return False
    # Block common private ranges by prefix (simple heuristic)
    private_prefixes = ("10.", "192.168.", "172.16.", "172.17.", "172.18.",
                        "172.19.", "172.20.", "172.30.", "172.31.")
    if any(host.startswith(pfx) for pfx in private_prefixes):
        return False
    return True


def _has_downloadable_extension(url: str) -> bool:
    path = urlparse(url).path.lower()
    return any(path.endswith(ext) for ext in SUPPORTED_EXTENSIONS)


def _sanitize_filename(url: str) -> str:
    """Derive a safe local filename from a URL."""
    raw = Path(urlparse(url).path).name
    # Remove query strings that may have leaked in
    raw = raw.split("?")[0].split("#")[0]
    # Keep only safe characters
    safe = re.sub(r"[^\w.\-]", "_", raw)
    if not safe or safe.startswith("."):
        safe = "file_" + str(abs(hash(url)))[-8:]
    # Ensure a recognised extension
    ext = Path(safe).suffix.lower()
    if ext not in SUPPORTED_EXTENSIONS:
        safe += ".pptx"
    return safe[:200]  # cap filename length


def _find_file_links(page_url: str, session: requests.Session) -> list[str]:
    """
    Fetch *page_url* and return all absolute links that point to supported files.
    Also recurses one level into iframes.
    """
    try:
        resp = session.get(
            page_url,
            headers=_HEADERS,
            timeout=(TIMEOUT_CONNECT, TIMEOUT_READ),
            allow_redirects=True,
        )
        resp.raise_for_status()
    except requests.RequestException as exc:
        print(f"[scraper] Could not fetch {page_url}: {exc}")
        return []

    soup = BeautifulSoup(resp.text, "lxml")
    links: list[str] = []

    for tag in soup.find_all("a", href=True):
        href = tag["href"].strip()
        abs_url = urljoin(page_url, href)
        if _has_downloadable_extension(abs_url) and _is_safe_url(abs_url):
            if abs_url not in links:
                links.append(abs_url)

    # Recurse into iframes (some IR portals embed slide viewers)
    for iframe in soup.find_all("iframe", src=True):
        iframe_url = urljoin(page_url, iframe["src"].strip())
        if _is_safe_url(iframe_url) and iframe_url != page_url:
            sub = _find_file_links(iframe_url, session)
            for u in sub:
                if u not in links:
                    links.append(u)

    return links


def _download_file(file_url: str, dest_dir: Path, session: requests.Session) -> Optional[Path]:
    """
    Download *file_url* into *dest_dir*.
    Returns the local Path on success, None on failure.
    """
    dest_dir.mkdir(parents=True, exist_ok=True)
    filename = _sanitize_filename(file_url)
    dest_path = dest_dir / filename

    if dest_path.exists():
        print(f"[scraper] Already present: {filename}")
        return dest_path

    try:
        with session.get(
            file_url,
            headers=_HEADERS,
            stream=True,
            timeout=(TIMEOUT_CONNECT, TIMEOUT_READ),
        ) as resp:
            resp.raise_for_status()

            # Honour Content-Length for size check
            content_length = int(resp.headers.get("content-length", 0))
            if content_length > MAX_FILE_SIZE_MB * 1024 * 1024:
                print(
                    f"[scraper] Skipping {filename}: "
                    f"file too large ({content_length // (1024*1024)} MB)"
                )
                return None

            with open(dest_path, "wb") as fh, tqdm(
                desc=filename,
                total=content_length or None,
                unit="B",
                unit_scale=True,
                leave=False,
            ) as pbar:
                downloaded = 0
                for chunk in resp.iter_content(chunk_size=65536):
                    fh.write(chunk)
                    downloaded += len(chunk)
                    pbar.update(len(chunk))
                    if downloaded > MAX_FILE_SIZE_MB * 1024 * 1024:
                        print(f"[scraper] Size limit exceeded for {filename}; aborting.")
                        dest_path.unlink(missing_ok=True)
                        return None

    except requests.RequestException as exc:
        print(f"[scraper] Failed to download {file_url}: {exc}")
        dest_path.unlink(missing_ok=True)
        return None

    print(f"[scraper] Downloaded: {filename}")
    return dest_path


def download_from_url(url: str, dest_dir: Path) -> list[Path]:
    """
    Given *url* (an IR page or a direct file link), find and download all
    supported PPTX/XLSX files.  Returns a list of local file paths.
    """
    url = url.strip()
    if not _is_safe_url(url):
        print(f"[scraper] Rejected URL (unsafe): {url}")
        return []

    session = requests.Session()
    print(f"\n[scraper] Scanning: {url}")

    # Direct link?
    if _has_downloadable_extension(url):
        file_urls = [url]
    else:
        file_urls = _find_file_links(url, session)

    if not file_urls:
        print(f"[scraper] No downloadable files found at: {url}")
        return []

    print(f"[scraper] Found {len(file_urls)} file(s) to download.")
    local_paths: list[Path] = []
    for fu in file_urls:
        path = _download_file(fu, dest_dir, session)
        if path:
            local_paths.append(path)

    return local_paths
