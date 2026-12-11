#code for pharmalink pdf
import pdfplumber
import pandas as pd
import os
import re

PDF_DIR = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\pdf"
EXCEL_DIR = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\excel"
os.makedirs(EXCEL_DIR, exist_ok=True)


ROW_REGEX = re.compile(
    r"""
    ^(?P<ndc>\d{10,11})\s+
    (?P<desc>[A-Z0-9\-\(\)\/\s\.@%]+?)\s+
    (?P<lot>[A-Z0-9]{4,10})\s+
    (?P<exp>\d{2}/\d{2}/\d{4})\s+
    (?P<pkg>\d+)\s+
    (?P<units>\d+)\s+
    (?P<qty>\d+)\s+
    \$(?P<unit_price>[\d,]+\.\d{2})\s+
    \$(?P<ext_price>[\d,]+\.\d{2})
    """,
    re.VERBOSE
)


def extract_rows(pdf_path):
    rows = []
    buffer = ""

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            lines = page.extract_text().split("\n")

            for line in lines:
                line = line.strip()

                # Skip headers / footers
                if not line or line.startswith(("Total", "This return", "Processing Fee")):
                    continue

                # Join wrapped description lines
                if re.match(r"^\d{10,11}\s", line):
                    buffer = line
                else:
                    buffer += " " + line

                match = ROW_REGEX.search(buffer)
                if match:
                    rows.append(match.groupdict())
                    buffer = ""

    return rows


for file in os.listdir(PDF_DIR):
    if not file.lower().endswith(".pdf"):
        continue

    pdf_path = os.path.join(PDF_DIR, file)
    excel_path = os.path.join(EXCEL_DIR, file.replace(".pdf", ".xlsx"))

    print(f"Processing: {file}")

    data = extract_rows(pdf_path)

    if not data:
        print("⚠ No data extracted")
        continue

    df = pd.DataFrame(data)

    # Cleanup
    df["unit_price"] = df["unit_price"].str.replace(",", "").astype(float)
    df["ext_price"] = df["ext_price"].str.replace(",", "").astype(float)

    df.rename(columns={
        "ndc": "NDC",
        "desc": "Description",
        "lot": "LOT",
        "exp": "EXP_DATE",
        "pkg": "PKG_SIZE",
        "units": "UNITS_PER_PKG",
        "qty": "QTY",
        "unit_price": "UNIT_PRICE",
        "ext_price": "EXTENDED_VALUE"
    }, inplace=True)

    df.to_excel(excel_path, index=False)

    print(f"✔ Saved: {excel_path}")

print("✅ PharmaLink PDF → Excel completed")
