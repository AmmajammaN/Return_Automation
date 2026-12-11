import pdfplumber
import pandas as pd
import os
import re

PDF_DIR = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\pdf"
EXCEL_DIR = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\excel"
os.makedirs(EXCEL_DIR, exist_ok=True)

# ---------------------------
# REGEX DEFINITIONS
# ---------------------------

PHARMALINK_REGEX = re.compile(
    r"""
    (?P<ndc>\d{10,11})\s+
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

PHARMALOGISTICS_REGEX = re.compile(
    r"""
    (?P<ndc>\d{10,11})\s+
    (?P<desc>[A-Za-z0-9\s\/\-]+)\s+
    (?P<size>\S+)\s+
    (?P<qty>\d+)\s+
    (?P<ext>\d+)\s+
    (?P<lot>[A-Z0-9]+)\s+
    (?P<exp>\d{2}/\d{2}/\d{4})\s+
    (?P<wac>[\d\.]+)\s+
    \$(?P<amt>[\d\.]+)
    """,
    re.VERBOSE
)

INMAR_REGEX = re.compile(
    r"""
    (?P<ndc>\d{10,11})\s+
    (?P<desc>[A-Z0-9\s\-\/]+)\s+
    (?P<lot>[A-Z0-9]+)\s+
    (?P<exp>\d{2}/\d{2}/\d{4})\s+
    (?P<qty>\d+)\s+
    \$(?P<price>[\d\.]+)\s+
    \$(?P<ext>[\d\.]+)
    """,
    re.VERBOSE
)

# ---------------------------
# DETECT PDF TYPE
# ---------------------------

def detect_vendor(text):
    if "PharmaLink" in text:
        return "PHARMALINK"
    if "Pharma Logistics" in text:
        return "PHARMALOGISTICS"
    if "INMAR" in text or "Inmar" in text:
        return "INMAR"
    return "UNKNOWN"

# ---------------------------
# TEXT EXTRACTION
# ---------------------------

def extract_text(pdf_path):
    full_text = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            txt = page.extract_text()
            if txt:
                full_text.extend(txt.split("\n"))
    return [line.strip() for line in full_text if line.strip()]

# ---------------------------
# PARSING ENGINE
# ---------------------------

def parse_lines(lines, vendor):
    rows = []
    buffer = ""

    regex = {
        "PHARMALINK": PHARMALINK_REGEX,
        "PHARMALOGISTICS": PHARMALOGISTICS_REGEX,
        "INMAR": INMAR_REGEX
    }.get(vendor)

    if not regex:
        return rows

    for line in lines:
        if re.match(r"^\d{10,11}", line):
            buffer = line
        else:
            buffer += " " + line

        match = regex.search(buffer)
        if match:
            rows.append(match.groupdict())
            buffer = ""

    return rows

# ---------------------------
# MAIN LOOP
# ---------------------------

for file in os.listdir(PDF_DIR):
    if not file.lower().endswith(".pdf"):
        continue

    pdf_path = os.path.join(PDF_DIR, file)
    excel_path = os.path.join(EXCEL_DIR, file.replace(".pdf", ".xlsx"))

    print(f"\nProcessing: {file}")

    lines = extract_text(pdf_path)
    vendor = detect_vendor(" ".join(lines[:50]))

    print(f"Detected Vendor: {vendor}")

    rows = parse_lines(lines, vendor)

    if not rows:
        print("⚠ No rows parsed")
        continue

    df = pd.DataFrame(rows)
    df.insert(0, "SOURCE_PDF", file)
    df.insert(1, "VENDOR", vendor)

    df.to_excel(excel_path, index=False)
    print(f"✔ Saved: {excel_path}")

print("\n✅ ALL PDFs processed successfully")
