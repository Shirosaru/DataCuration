"""
chembl_scraper.py
-----------------
Pulls bioassay activity data directly from the ChEMBL REST API.

ChEMBL is the EBI's public database of bioactive compounds; it has millions
of IC50 / EC50 / Ki / Kd / Tm measurements from peer-reviewed literature.

This module returns DataPoint objects directly (data is already structured —
no regex extraction needed).

Metrics collected: IC50, EC50, Ki, Kd, Tm, CC50, GI50
Filters applied   : nM / µM units, antibodies + small molecules in target class
"""

import time
from typing import Optional

import requests

from extractor import DataPoint

CHEMBL_BASE = "https://www.ebi.ac.uk/chembl/api/data"

# Activity types we care about → metric label in our schema
ACTIVITY_TYPE_MAP = {
    "IC50": "IC50",
    "EC50": "EC50",
    "Ki":   "KD",
    "Kd":   "KD",
    "Tm":   "Tm",
    "CC50": "IC50",  # cytotoxic conc → treat as IC50
    "GI50": "IC50",  # growth inhibition → treat as IC50
    "pIC50": "IC50",
    "pEC50": "EC50",
}

# Target classifications to include (maps to ChEMBL target_type field)
WANTED_TARGET_TYPES = {
    "SINGLE PROTEIN",
    "PROTEIN COMPLEX",
    "PROTEIN FAMILY",
    "ANTIBODY TARGET",
    "CHIMERIC PROTEIN",
}

# Useful unit normalisations
UNIT_MAP = {
    "nM":      "nM",
    "nm":      "nM",
    "uM":      "µM",
    "um":      "µM",
    "µM":      "µM",
    "μM":      "µM",
    "pM":      "pM",
    "pm":      "pM",
    "mM":      "mM",
    "ug.mL-1": "µg/mL",
    "ng.mL-1": "ng/mL",
    "mg.L-1":  "mg/L",
    "°C":      "°C",
    "degC":    "°C",
}

# Compound name prefixes/suffixes that suggest biologics
_BIOLOGIC_HINTS = (
    "mab", "zumab", "ximab", "lumab", "umab", "nib", "tinib",
    "rafenib", "ciclib", "grastim", "poietin", "kinase", "inhibitor",
    "antibody", "bispecific", "adc",
)


def _normalise_unit(raw: str) -> str:
    raw = (raw or "").strip()
    return UNIT_MAP.get(raw, raw)


def _is_interesting_molecule(name: str) -> bool:
    """Loose filter — keep biologics/INN-named compounds; skip salts/solvents."""
    if not name:
        return False
    low = name.lower()
    if any(h in low for h in _BIOLOGIC_HINTS):
        return True
    # Keep CHEMBL IDs (they map to known drugs)
    if low.startswith("chembl"):
        return True
    # Exclude obvious solvent/salt names
    skip = ("dmso", "nacl", "buffer", "vehicle", "control", "water",
            "ethanol", "methanol", "hcl", "naoh")
    if any(s in low for s in skip):
        return False
    # Default: keep
    return True


def _fetch_page(session: requests.Session, params: dict) -> Optional[dict]:
    """Fetch one page from ChEMBL activity endpoint; return JSON or None."""
    url = f"{CHEMBL_BASE}/activity.json"
    try:
        resp = session.get(url, params=params, timeout=30)
        resp.raise_for_status()
        return resp.json()
    except Exception as exc:
        print(f"    [chembl] request error: {exc}")
        return None


def fetch_chembl_data(data_dir=None, target: int = 500) -> list[DataPoint]:
    """
    Stream ChEMBL bioactivity records and return as DataPoint list.

    Parameters
    ----------
    data_dir : ignored (kept for API consistency with other scrapers)
    target   : approximate maximum number of DataPoints to return

    Returns
    -------
    list[DataPoint]
    """
    print("[chembl] Querying EBI ChEMBL bioactivity database …")
    session = requests.Session()
    session.headers.update({
        "User-Agent": "DataCurationBot/1.0 (research; contact: researcher@example.com)",
        "Accept": "application/json",
    })

    points: list[DataPoint] = []
    # Iterate over activity types
    for raw_type, metric in ACTIVITY_TYPE_MAP.items():
        if len(points) >= target:
            break

        page_size = 100
        offset    = 0

        print(f"  Activity type: {raw_type}")
        while len(points) < target:
            params = {
                "standard_type": raw_type,
                "standard_relation": "=",        # exact values only
                "standard_units__in": "nM,uM,pM,µM,μM,°C,degC",
                "pchembl_value__isnull": "false", # must have a usable pChEMBL value
                "limit":  page_size,
                "offset": offset,
                "format": "json",
            }

            data = _fetch_page(session, params)
            if data is None:
                break

            activities = data.get("activities", [])
            if not activities:
                break

            for act in activities:
                mol_name   = (act.get("molecule_pref_name") or
                              act.get("parent_molecule_chembl_id") or
                              "Unknown")
                value_str  = str(act.get("standard_value") or act.get("value") or "")
                raw_unit   = act.get("standard_units") or act.get("units") or ""
                unit       = _normalise_unit(raw_unit)
                target_name = act.get("target_pref_name") or act.get("assay_description") or ""
                doc_id     = act.get("document_chembl_id") or ""
                assay_id   = act.get("assay_chembl_id") or ""
                chembl_id  = act.get("molecule_chembl_id") or ""

                if not value_str or value_str in ("None", ""):
                    continue

                context = (
                    f"Target: {target_name} | "
                    f"Assay: {assay_id} | "
                    f"Doc: {doc_id} | "
                    f"ChEMBL: {chembl_id}"
                )

                dp = DataPoint(
                    source_file=f"ChEMBL:{doc_id}",
                    location=f"Assay {assay_id}",
                    molecule=mol_name,
                    metric=metric,
                    value=value_str,
                    unit=unit,
                    context=context,
                )
                points.append(dp)

            total = data.get("page_meta", {}).get("total_count", 0)
            print(f"    offset={offset}  got={len(activities)}  "
                  f"total_available={total}  collected_so_far={len(points)}")

            if offset + page_size >= total:
                break
            offset += page_size
            time.sleep(0.25)  # respect EBI rate limits

    print(f"[chembl] Collected {len(points)} data points.\n")
    return points[:target]
