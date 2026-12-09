import os
import pymupdf as fitz  # PyMuPDF (fitz alias kept for backward-compatible API)
from paddleocr import PaddleOCR
from openpyxl import Workbook
from openpyxl.styles import PatternFill

PDF_PATH = "input_sheets.pdf"
TEMP_IMG_DIR = "temp_pages"
OUT_XLSX = "extracted_records.xlsx"

os.makedirs(TEMP_IMG_DIR, exist_ok=True)

# 1. Render PDF pages to PNG at 300 DPI
doc = fitz.open(PDF_PATH)
page_images = []
for i, page in enumerate(doc):
    pix = page.get_pixmap(dpi=300)
    img_path = os.path.join(TEMP_IMG_DIR, f"page_{i+1:03d}.png")
    pix.save(img_path)
    page_images.append(img_path)

# 2. Initialize PaddleOCR (disable extra orientation/unwarping steps for speed on flat scans)
ocr = PaddleOCR(
    use_doc_orientation_classify=False,
    use_doc_unwarping=False,
    use_textline_orientation=False,
    engine="paddle",
)

# 3. Create Excel workbook
wb = Workbook()
ws = wb.active
ws.title = "Records"
headers = ["Page", "S No", "MSISDN", "ICCID", "Account No", "Meter No (Manual)", "Raw OCR Line"]
ws.append(headers)

yellow_fill = PatternFill(start_color="FFF9C4", end_color="FFF9C4", fill_type="solid")

for page_idx, img_path in enumerate(page_images, start=1):
    results = ocr.predict(img_path)
    for res in results:
        # Depending on version/output structure, inspect rec_texts if needed
        texts = res.get("rec_texts", []) if isinstance(res, dict) else getattr(res, "rec_texts", [])
        for line in texts:
            cleaned = line.strip()
            if not cleaned:
                continue

            # Example simple parser for lines containing MSISDN (starts with 3...) and ICCID (18+ digits starting with 89...)
            tokens = cleaned.split()
            msisdn = next((t for t in tokens if t.isdigit() and len(t) == 10 and t.startswith("3")), "")
            iccid = next((t for t in tokens if t.isdigit() and len(t) >= 18 and t.startswith("89")), "")
            sno = tokens[0] if (tokens and tokens[0].isdigit() and int(tokens[0]) <= 200) else ""

            row_num = ws.max_row + 1
            ws.cell(row=row_num, column=1, value=page_idx)
            ws.cell(row=row_num, column=2, value=sno)

            c_msisdn = ws.cell(row=row_num, column=3, value=msisdn)
            c_msisdn.number_format = "@"

            c_iccid = ws.cell(row=row_num, column=4, value=iccid)
            c_iccid.number_format = "@"

            ws.cell(row=row_num, column=5, value="")  # Account No (blank on your form)

            c_meter = ws.cell(row=row_num, column=6, value="")  # Manual Meter No
            c_meter.fill = yellow_fill

            ws.cell(row=row_num, column=7, value=cleaned)

wb.save(OUT_XLSX)
print(f"Done. Saved to {OUT_XLSX}")
