import pdfplumber
import pandas as pd
import os
import re

PDF_DIR = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\pdf"
EXCEL_DIR = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\excel"

os.makedirs(EXCEL_DIR, exist_ok=True)

# Regex pattern for one full data row
ROW_PATTERN = re.compile(
    r"""
    ^(?P<ndc>\d{10,11})\s+
    (?P<description>.+?)\s+
    (?P<lot>[A-Z0-9]{4,10})\s+
    (?P<exp>\d{2}/\d{2}/\d{4}|unknown)\s+
    (?P<fpe>[A-Z])\s+
    (?P<qty>\d+)\s+
    (?P<partial>\d+%)\s+
    (?P<unit>\d+\.\d+)\s+
    (?P<extended>\d+\.\d+)
    $
    """,
    re.VERBOSE
)

for file in os.listdir(PDF_DIR):
    if not file.lower().endswith(".pdf"):
        continue

    pdf_path = os.path.join(PDF_DIR, file)
    excel_path = os.path.join(EXCEL_DIR, file.replace(".pdf", ".xlsx"))

    print(f"Processing: {file}")

    rows = []

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue

            for line in text.split("\n"):
                line = line.strip()

                # Skip headers
                if line.startswith("NDC") or "DESCRIPTION" in line:
                    continue

                match = ROW_PATTERN.match(line)
                if match:
                    rows.append(match.groupdict())

    if rows:
        df = pd.DataFrame(rows)
        df.columns = [
            "NDC/UPC",
            "Description",
            "LOT#",
            "EXP. DATE",
            "F/P/E",
            "QTY",
            "PARTIAL",
            "UNIT COST",
            "EXTENDED COST"
        ]

        df.to_excel(excel_path, index=False)
        print(f"✔ Saved: {excel_path}")
    else:
        print("⚠ No valid rows detected")

print("✅ PDF → Excel completed successfully")
