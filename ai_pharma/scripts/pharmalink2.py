import pdfplumber
import pandas as pd
import os
import re

# ==========================================================
# PATHS
# ==========================================================
PDF_DIR = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\pdf"
EXCEL_DIR = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\excel"
os.makedirs(EXCEL_DIR, exist_ok=True)

# ==========================================================
# COMMON HELPERS
# ==========================================================
def extract_lines(pdf_path):
    lines = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if text:
                lines.extend([l.strip() for l in text.split("\n") if l.strip()])
    return lines


def detect_vendor(text):
    t = text.lower()

    if "inmar" in t:
        return "INMAR"

    if "pharma logistics" in t or "pharmalogistics" in t:
        return "PHARMALOGISTICS"

    # PharmaLink PDFs often do NOT say "PharmaLink"
    if re.search(r"\d{10,11}.*\$\d+\.\d+\s+\$\d+\.\d+", text, re.S):
        return "PHARMALINK"

    return "UNKNOWN"

# ==========================================================
# PHARMALOGISTICS (REGEX – WORKING)
# ==========================================================
PHARMALOGISTICS_REGEX = re.compile(
    r"""
    (?P<NDC>\d{10,11})\s+
    (?P<DESCRIPTION>[A-Za-z0-9\s\/\-]+)\s+
    (?P<SIZE>\S+)\s+
    (?P<QTY>\d+)\s+
    (?P<EXT>\d+)\s+
    (?P<LOT>[A-Z0-9]+)\s+
    (?P<EXP_DATE>\d{2}/\d{2}/\d{4})\s+
    (?P<WAC>[\d.]+)\s+
    \$(?P<AMOUNT>[\d.]+)
    """,
    re.VERBOSE
)


def parse_pharmalogistics(lines):
    rows, buffer = [], ""
    for line in lines:
        buffer = line if re.match(r"^\d{10,11}", line) else buffer + " " + line
        m = PHARMALOGISTICS_REGEX.search(buffer)
        if m:
            rows.append(m.groupdict())
            buffer = ""
    return rows

# ==========================================================
# PHARMALINK v1 (SIMPLE LAYOUT)
# ==========================================================
PHARMALINK_REGEX = re.compile(
    r"""
    (?P<NDC>\d{10,11})\s+
    (?P<DESCRIPTION>.+?)\s+
    (?P<LOT>[A-Z0-9]+)\s+
    (?P<EXP_DATE>\d{2}/\d{2}/\d{4})\s+
    (?P<PKG>\d+)\s+
    (?P<UNITS>\d+)\s+
    (?P<QTY>\d+)\s+
    \$(?P<UNIT_PRICE>[\d,.]+)\s+
    \$(?P<EXTENDED_PRICE>[\d,.]+)
    """,
    re.VERBOSE
)


def parse_pharmalink_v1(lines):
    rows, buffer = [], ""
    for line in lines:
        buffer = line if re.match(r"^\d{10,11}", line) else buffer + " " + line
        m = PHARMALINK_REGEX.search(buffer)
        if m:
            rows.append(m.groupdict())
            buffer = ""
    return rows

# ==========================================================
# PHARMALINK v2 (SMART – MULTI-LINE)
# ==========================================================
PL2_ROW_END = re.compile(r"\$\d+\.\d+\s+\$\d+\.\d+$")

PL2_ROW_PATTERN = re.compile(
    r"""
    (?P<ndc>\d{10,11})\s+
    (?P<body>.*?)
    \$(?P<unit>[\d.]+)\s+
    \$(?P<extended>[\d.]+)
    """,
    re.VERBOSE | re.IGNORECASE | re.DOTALL
)


def parse_pharmalink_v2(pdf_path):
    rows, buffer = [], ""

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue

            for line in text.split("\n"):
                line = line.strip()

                if not line or "TOTAL NDC COUNT" in line.upper():
                    continue

                if re.match(r"^\d{10,11}\s+", line):
                    buffer = line
                elif buffer:
                    buffer += " " + line

                if buffer and PL2_ROW_END.search(buffer):
                    m = PL2_ROW_PATTERN.search(buffer)
                    if m:
                        parts = m.group("body").split()
                        qty = lot = exp = ""

                        while parts:
                            token = parts[-1]
                            if re.fullmatch(r"\d+", token):
                                qty = parts.pop()
                            elif re.fullmatch(r"\d{1,2}/\d{4}", token):
                                exp = parts.pop()
                            elif re.fullmatch(r"[A-Z0-9]{4,10}", token):
                                lot = parts.pop()
                            else:
                                break

                        rows.append({
                            "NDC": m.group("ndc"),
                            "DESCRIPTION": " ".join(parts),
                            "LOT": lot,
                            "EXP_DATE": exp,
                            "QTY": qty,
                            "UNIT_PRICE": m.group("unit"),
                            "EXTENDED_PRICE": m.group("extended")
                        })
                    buffer = ""

    return rows

# ==========================================================
# INMAR (SMART – VERIFIED)
# ==========================================================
ROW_END = re.compile(r"\d+\.\d+\s+\d+\.\d+$")

ROW_PATTERN = re.compile(
    r"""
    (?P<ndc>\d{10,11})\s+
    (?P<body>.*?)
    (?P<unit>\d+\.\d+)\s+
    (?P<extended>\d+\.\d+)
    """,
    re.VERBOSE | re.IGNORECASE
)


def smart_split(body):
    parts = body.split()
    exp = lot = fpe = qty = partial = ""

    while parts:
        t = parts[-1]
        if re.fullmatch(r"\d+%", t):
            partial = parts.pop()
        elif re.fullmatch(r"\d+", t):
            qty = parts.pop()
        elif re.fullmatch(r"[PFE]", t):
            fpe = parts.pop()
        elif re.fullmatch(r"\d{2}/\d{2}/\d{4}|unknown|UNK", t, re.I):
            exp = parts.pop()
        elif re.fullmatch(r"[A-Z0-9]{4,10}", t):
            lot = parts.pop()
        else:
            break

    return " ".join(parts), lot, exp, fpe, qty, partial


def parse_inmar(pdf_path):
    rows, buffer = [], ""

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue

            for line in text.split("\n"):
                line = line.strip()
                if not line or "DESCRIPTION" in line:
                    continue

                if re.match(r"^\d{10,11}", line):
                    buffer = line
                elif buffer:
                    buffer += " " + line

                if buffer and ROW_END.search(buffer):
                    m = ROW_PATTERN.search(buffer)
                    if m:
                        desc, lot, exp, fpe, qty, partial = smart_split(m.group("body"))
                        rows.append({
                            "NDC": m.group("ndc"),
                            "DESCRIPTION": desc,
                            "LOT": lot,
                            "EXP_DATE": exp,
                            "QTY": qty,
                            "UNIT_COST": m.group("unit"),
                            "EXTENDED_COST": m.group("extended")
                        })
                    buffer = ""

    return rows

# ==========================================================
# MAIN LOOP
# ==========================================================
for file in os.listdir(PDF_DIR):
    if not file.lower().endswith(".pdf"):
        continue

    pdf_path = os.path.join(PDF_DIR, file)
    excel_path = os.path.join(EXCEL_DIR, file.replace(".pdf", ".xlsx"))

    print(f"\nProcessing: {file}")
    lines = extract_lines(pdf_path)
    vendor = detect_vendor(" ".join(lines[:50]))
    print(f"Detected Vendor: {vendor}")

    rows = []

    if vendor == "PHARMALINK":
        rows = parse_pharmalink_v1(lines)
        if not rows:
            print("↪ Using PharmaLink v2 (smart)")
            rows = parse_pharmalink_v2(pdf_path)

    elif vendor == "PHARMALOGISTICS":
        rows = parse_pharmalogistics(lines)

    elif vendor == "INMAR":
        rows = parse_inmar(pdf_path)

    if not rows:
        print("⚠ No rows parsed")
        continue

    df = pd.DataFrame(rows)
    df.insert(0, "SOURCE_PDF", file)
    df.insert(1, "VENDOR", vendor)

    df.to_excel(excel_path, index=False)
    print(f"✔ Saved: {excel_path}")

print("\n✅ ALL PDFs processed successfully")
