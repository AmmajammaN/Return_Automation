import pytesseract
from pdf2image import convert_from_bytes
import pandas as pd
import re
import os

# -------------------- PATHS --------------------
PDF_PATH = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\pdf\image02-09-2026-110840.pdf"
OUT_EXCEL = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\excel\CHECKS.xlsx"

TESSERACT_PATH = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
POPPLER_PATH = r"C:\Users\admin\AppData\Local\Programs\poppler-23.11.0\Library\bin"

pytesseract.pytesseract.tesseract_cmd = TESSERACT_PATH
# ------------------------------------------------

rows = []

current_customer = None
current_check = None

# ---------- READ PDF ----------
with open(PDF_PATH, "rb") as f:
    pdf_bytes = f.read()

pages = convert_from_bytes(
    pdf_bytes,
    dpi=300,
    poppler_path=POPPLER_PATH
)

for page in pages:
    text = pytesseract.image_to_string(page, config="--psm 6")

    for line in text.split("\n"):
        line = line.strip()
        if not line:
            continue

        # -------- CUSTOMER NAME (TOP HEADER) --------
        if (
            current_customer is None
            and line.isupper()
            and len(line) > 8
            and not re.search(r"\d", line)
            and "PAYMENT" not in line
            and "ADVICE" not in line
            and "NOTE" not in line
        ):
            current_customer = line

        # -------- CHECK NUMBER (UPDATE EVERY TIME FOUND) --------
        if re.search(r"check", line, re.IGNORECASE):
            nums = re.findall(r"\d{4,}", line)
            if nums:
                current_check = nums[0]

        # -------- INVOICE LINE --------
        invoice_match = re.search(r"\b\d{6,}\b", line)
        amounts = re.findall(r"\d[\d,]*\.\d{2}", line)

        if invoice_match and len(amounts) >= 3:
            rows.append({
                "Customer Name": current_customer,
                "Check Number": current_check,
                "Invoice Number": invoice_match.group(),
                "Gross Amount": amounts[-3].replace(",", ""),
                "Amount Paid": amounts[-2].replace(",", ""),
                "Net Amount": amounts[-1].replace(",", "")
            })

# ---------- EXPORT ----------
df = pd.DataFrame(rows)

if df.empty:
    raise Exception("❌ No data extracted – OCR layout may have changed")

os.makedirs(os.path.dirname(OUT_EXCEL), exist_ok=True)
df.to_excel(OUT_EXCEL, index=False)

print("✅ ALL CHECK AND INVOICE DATA GENERATED SUCCESSFULLY")
