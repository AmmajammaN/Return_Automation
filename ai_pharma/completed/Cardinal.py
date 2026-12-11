import pdfplumber
import pandas as pd
import os

PDF_PATH = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Payment Advice Note from 02042026.pdf"
OUT_EXCEL = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\excel\PAYMENT_ADVICE.xlsx"

all_rows = []
headers = None

with pdfplumber.open(PDF_PATH) as pdf:
    for page_no, page in enumerate(pdf.pages, start=1):
        tables = page.extract_tables()

        if not tables:
            continue

        for table in tables:
            for row in table:
                # Skip empty rows
                if not row or all(cell is None for cell in row):
                    continue

                # First valid row → header
                if headers is None:
                    headers = [cell.strip() if cell else "" for cell in row]
                    continue

                # Skip TOTAL rows
                row_text = " ".join(cell for cell in row if cell)
                if "TOTAL" in row_text.upper():
                    continue

                cleaned = [cell.strip() if cell else "" for cell in row]
                all_rows.append(cleaned)

if not all_rows:
    raise Exception("❌ No table data extracted. PDF is likely scanned.")

df = pd.DataFrame(all_rows, columns=headers)

os.makedirs(os.path.dirname(OUT_EXCEL), exist_ok=True)
df.to_excel(OUT_EXCEL, index=False)

print("✅ Payment Advice Excel generated successfully")
