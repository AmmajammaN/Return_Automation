import pdfplumber
import pandas as pd
import re
import os

PDF_DIR = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\pdf"
OUTPUT_EXCEL = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\excel\INMAR_OUTPUT.xlsx"

invoice_text = []
products = []

def is_rx_line(line):
    return bool(re.match(r"^\s*\d{11}\s+", line))

def parse_rx_line(line):
    return {
        "NDC": line[0:15].strip(),
        "DESCRIPTION": line[15:50].strip(),
        "LOT": line[50:65].strip(),
        "EXP_DATE": line[65:78].strip(),
        "FPE": line[78:85].strip(),
        "QTY": line[85:95].strip(),
        "PARTIAL_%": line[95:105].strip(),
        "UNIT_COST": line[105:120].strip(),
        "EXTENDED_COST": line[120:].strip()
    }

for file in os.listdir(PDF_DIR):
    if not file.lower().endswith(".pdf"):
        continue

    pdf_path = os.path.join(PDF_DIR, file)
    print("Processing:", file)

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue

            for line in text.split("\n"):
                if is_rx_line(line):
                    products.append(parse_rx_line(line))
                elif len(line.strip()) > 20:
                    invoice_text.append({"Text": line.strip()})

df_text = pd.DataFrame(invoice_text).drop_duplicates()
df_products = pd.DataFrame(products)

os.makedirs(os.path.dirname(OUTPUT_EXCEL), exist_ok=True)

with pd.ExcelWriter(OUTPUT_EXCEL, engine="openpyxl") as writer:
    df_text.to_excel(writer, sheet_name="Invoice_Text", index=False)
    df_products.to_excel(writer, sheet_name="RX_Products", index=False)

print("✅ Excel generated successfully")
