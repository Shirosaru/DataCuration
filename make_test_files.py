"""
make_test_files.py
------------------
Creates sample test files in the data/ directory so the pipeline can be
validated without needing an internet connection.
"""
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
import openpyxl

DATA_DIR = Path("data")
DATA_DIR.mkdir(exist_ok=True)

# ── PPTX test file ────────────────────────────────────────────────────────────
prs = Presentation()
blank = prs.slide_layouts[5]  # blank layout

# Slide 1 – text-based metrics
slide1 = prs.slides.add_slide(blank)
txBox = slide1.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(8), Inches(5))
tf = txBox.text_frame
tf.text = (
    "Compound-1: EC50 = 0.42 nM, IC50 = 1.2 nM\n"
    "Anti-CD3 mAb: Tm = 72.3 °C, HIC RT = 8.5 min\n"
    "ADC-001: DAR = 3.8, SEC purity = 98.2%\n"
    "XYZ-456: KD = 0.15 nM, SMAC = 5.2 nM\n"
    "Compound-2: CEC = 12.4 nM, Cmax = 250 nM\n"
)

# Slide 2 – table-based metrics
slide2 = prs.slides.add_slide(blank)
rows, cols = 5, 5
table = slide2.shapes.add_table(rows, cols, Inches(0.3), Inches(0.3), Inches(9), Inches(4)).table
headers = ["Molecule", "EC50 (nM)", "IC50 (nM)", "Tm (°C)", "HIC RT (min)"]
data = [
    ["Compound-A",  "0.25",  "0.80",  "68.5",  "9.2"],
    ["Compound-B",  "1.10",  "3.50",  "74.0",  "7.8"],
    ["mAb-001",     "<0.10", "0.30",  "71.2",  "10.1"],
    ["BsAb-XY",     "0.55",  "1.80",  "69.8",  "8.4"],
]
for ci, hdr in enumerate(headers):
    table.cell(0, ci).text = hdr
for ri, row in enumerate(data, 1):
    for ci, val in enumerate(row):
        table.cell(ri, ci).text = val

pptx_path = DATA_DIR / "test_pharma_deck.pptx"
prs.save(str(pptx_path))
print(f"Created: {pptx_path}")

# ── XLSX test file ────────────────────────────────────────────────────────────
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Characterisation"
excel_headers = ["Molecule", "EC50 (nM)", "IC50 (nM)", "Tm (°C)", "KD (nM)", "DAR", "SEC (%)"]
excel_data = [
    ["Antibody-1",  "0.18",  "0.55",  "70.1",  "0.08",  "3.9",  "99.1"],
    ["Antibody-2",  "0.45",  "1.20",  "68.3",  "0.22",  "4.0",  "97.5"],
    ["ADC-XY",      "2.10",  "6.80",  "66.0",  "1.10",  "3.6",  "96.2"],
    ["Construct-3", "<0.10", "0.28",  "73.5",  "0.05",  "4.1",  "98.8"],
]
ws.append(excel_headers)
for row in excel_data:
    ws.append(row)

# Second sheet: transposed (metric names in column A)
ws2 = wb.create_sheet("Summary")
ws2.append(["Metric",   "Compound-A", "Compound-B", "mAb-001"])
ws2.append(["EC50 (nM)", "0.25",       "1.10",       "<0.10"])
ws2.append(["IC50 (nM)", "0.80",       "3.50",       "0.30"])
ws2.append(["Tm (°C)",   "68.5",       "74.0",       "71.2"])
ws2.append(["SMAC (nM)", "4.5",        "12.0",       "2.8"])
ws2.append(["CEC (nM)",  "8.2",        "19.5",       "5.1"])

xlsx_path = DATA_DIR / "test_characterisation.xlsx"
wb.save(str(xlsx_path))
print(f"Created: {xlsx_path}")
