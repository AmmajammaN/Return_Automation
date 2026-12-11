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
# RAW TEXT EXTRACTION (SENTENCES / WORDS)
# ==========================================================
def extract_raw_text(pdf_path):
    rows = []
    with pdfplumber.open(pdf_path) as pdf:
        for page_no, page in enumerate(pdf.pages, start=1):
            text = page.extract_text()
            if not text:
                continue

            for line_no, line in enumerate(text.split("\n"), start=1):
                line = line.strip()
                if line:
                    rows.append({
                        "PAGE": page_no,
                        "LINE_NO": line_no,
                        "TEXT": line
                    })
    return rows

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

    # PharmaLink layout detection
    if re.search(r"\d{10,11}.*\$\d+\.\d+\s+\$\d+\.\d+", text, re.S):
        return "PHARMALINK"

    return "UNKNOWN"

# ==========================================================
# PHARMALOGISTICS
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
    rows, buffer, trace = [], "", []
    for line in lines:
        buffer = line if re.match(r"^\d{10,11}", line) else buffer + " " + line
        m = PHARMALOGISTICS_REGEX.search(buffer)
        if m:
            rows.append(m.groupdict())
            trace.append(buffer)
            buffer = ""
    return rows, trace

# ==========================================================
# PHARMALINK v1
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
    rows, buffer, trace = [], "", []
    for line in lines:
        buffer = line if re.match(r"^\d{10,11}", line) else buffer + " " + line
        m = PHARMALINK_REGEX.search(buffer)
        if m:
            rows.append(m.groupdict())
            trace.append(buffer)
            buffer = ""
    return rows, trace

# ==========================================================
# PHARMALINK v2 (SMART)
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
    rows, trace, buffer = [], [], ""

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
                            t = parts[-1]
                            if re.fullmatch(r"\d+", t):
                                qty = parts.pop()
                            elif re.fullmatch(r"\d{1,2}/\d{4}", t):
                                exp = parts.pop()
                            elif re.fullmatch(r"[A-Z0-9]{4,10}", t):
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
                        trace.append(buffer)

                    buffer = ""

    return rows, trace

# ==========================================================
# INMAR (SMART)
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
    exp = lot = fpe = qty = ""

    while parts:
        t = parts[-1]
        if re.fullmatch(r"\d+", t):
            qty = parts.pop()
        elif re.fullmatch(r"[A-Z0-9]{4,10}", t):
            lot = parts.pop()
        elif re.fullmatch(r"\d{2}/\d{2}/\d{4}|UNK|UNKNOWN", t, re.I):
            exp = parts.pop()
        else:
            break

    return " ".join(parts), lot, exp, qty


def parse_inmar(pdf_path):
    rows, trace, buffer = [], [], ""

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
                        desc, lot, exp, qty = smart_split(m.group("body"))
                        rows.append({
                            "NDC": m.group("ndc"),
                            "DESCRIPTION": desc,
                            "LOT": lot,
                            "EXP_DATE": exp,
                            "QTY": qty,
                            "UNIT_COST": m.group("unit"),
                            "EXTENDED_COST": m.group("extended")
                        })
                        trace.append(buffer)

                    buffer = ""

    return rows, trace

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

    rows, trace = [], []

    if vendor == "PHARMALINK":
        rows, trace = parse_pharmalink_v1(lines)
        if not rows:
            print("↪ Using PharmaLink v2 (smart)")
            rows, trace = parse_pharmalink_v2(pdf_path)

    elif vendor == "PHARMALOGISTICS":
        rows, trace = parse_pharmalogistics(lines)

    elif vendor == "INMAR":
        rows, trace = parse_inmar(pdf_path)

    raw_text = extract_raw_text(pdf_path)

    with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
        if rows:
            pd.DataFrame(rows).to_excel(writer, index=False, sheet_name="ITEMS")

        if raw_text:
            pd.DataFrame(raw_text).to_excel(writer, index=False, sheet_name="RAW_TEXT")

        if trace:
            pd.DataFrame({"USED_RAW_LINES": trace}).to_excel(
                writer, index=False, sheet_name="TRACE_USED_LINES"
            )

    print(f"✔ Saved: {excel_path}")

print("\n✅ ALL PDFs processed successfully")
