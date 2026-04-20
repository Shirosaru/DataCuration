# DataCuration

A work-in-progress pipeline for scraping and curating pharma/biotech characterisation metrics from public data sources.

> **Status: early / experimental** — the code works end-to-end in happy-path cases but is not hardened. Expect rough edges, fragile regex matching, and incomplete error handling.

---

## What it does

Pulls raw data from four sources, extracts numeric metrics, and writes a formatted Excel workbook.

| Source | Script | What it fetches |
|---|---|---|
| SEC EDGAR | `edgar_scraper.py` | 8-K investor presentations (HTML/PDF/XLSX) from biotech/pharma filers |
| ChEMBL | `chembl_scraper.py` | Structured bioassay data (IC50, EC50, Ki, Kd) via EBI API |
| PubMed Central | `pubmed_scraper.py` | Open-access full-text articles via NCBI E-utilities |
| bioRxiv / medRxiv | `biorxiv_scraper.py` | Preprints filtered by pharma/drug-discovery keywords |

Metrics extracted: `EC50`, `IC50`, `Tm`, `HIC`, `SMAC`, `CEC`, `KD`, `DAR`, `SEC`, `Tmax`, `Cmax`, `AUC`

---

## Project structure

```
.
├── batch_curate.py       # end-to-end pipeline (all sources → Excel)
├── curate.py             # single-source orchestrator (URL / file / directory)
├── extractor.py          # regex-based metric extraction from PPTX, XLSX, HTML
├── scraper.py            # downloads PPTX/XLSX from investor-relations pages
├── edgar_scraper.py      # SEC EDGAR fetcher
├── chembl_scraper.py     # ChEMBL API fetcher
├── pubmed_scraper.py     # PubMed Central fetcher
├── biorxiv_scraper.py    # bioRxiv/medRxiv fetcher
├── make_test_files.py    # generates synthetic test PPTX/XLSX fixtures
├── requirements.txt
├── data/                 # downloaded source files (gitignored by default)
│   ├── biorxiv/
│   ├── edgar/
│   └── pubmed/
└── output/               # curated Excel workbooks
```

---

## Quick start

```bash
pip install -r requirements.txt
```

### Run the full batch pipeline
```bash
python batch_curate.py
```

### Options
```
--target N        aim for ~N EDGAR files (default 60)
--no-download     skip downloading; reprocess files already in data/
--no-chembl       skip ChEMBL
--no-pubmed       skip PubMed/PMC
--no-biorxiv      skip bioRxiv
--output FILE     custom output path (default: output/curated_<timestamp>.xlsx)
```

### Curate a single source
```bash
# From an investor-relations URL
python curate.py --url https://www.company.com/investors/presentations

# From a local file
python curate.py --file path/to/deck.pptx

# From a local directory
python curate.py --dir path/to/slides/
```

---

## Known limitations / TODO

- **Regex extraction is fragile** — patterns in `extractor.py` match common formats but will miss non-standard notation and produce false positives on ambiguous text.
- **No PDF text extraction** — PDF files are downloaded but not yet parsed (no `pdfplumber`/`pymupdf` integration).
- **Molecule name detection is heuristic** — relies on nearby text and table row headers; accuracy varies widely.
- **No deduplication** — the same data point can appear multiple times if a file is processed more than once or the same metric appears in multiple places.
- **Rate limiting is minimal** — NCBI and bioRxiv requests use simple `sleep()` delays; no retry/backoff logic.
- **EDGAR HTML parsing is best-effort** — investor presentations use highly varied HTML structures; many slides yield zero extractions.
- **ChEMBL scraper coverage** — only a subset of assay types and targets is queried; not comprehensive.
- **No tests** — `make_test_files.py` generates fixtures but there is no test suite.
- **Output validation** — extracted values are not range-checked or sanity-validated before writing to Excel.

---

## Dependencies

```
requests, beautifulsoup4, python-pptx, openpyxl, pandas, lxml, tqdm, xlrd
```
