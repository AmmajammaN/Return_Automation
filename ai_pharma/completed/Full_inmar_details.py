import os
import glob
import pdfplumber
import pandas as pd
import re
from collections import defaultdict
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

# ==========================================================
# PATHS — only folders needed, filenames are auto-detected
# ==========================================================
PDF_DIR  = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\pdf"
EXCEL_DIR = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\excel"
os.makedirs(EXCEL_DIR, exist_ok=True)

# ==========================================================
# HELPER: group PDF words into lines by vertical position
# ==========================================================
def get_word_lines(page):
    words = page.extract_words(use_text_flow=False)
    lines_by_top = defaultdict(list)
    for w in words:
        top_key = round(w['top'] / 5) * 5
        lines_by_top[top_key].append(w)
    return [(t, sorted(v, key=lambda w: w['x0'])) for t, v in sorted(lines_by_top.items())]


# ==========================================================
# SHEET 1 — INVOICE HEADER
# ==========================================================
def parse_header(pdf_path):
    with pdfplumber.open(pdf_path) as pdf:
        page   = pdf.pages[0]
        wlines = get_word_lines(page)
        text   = page.extract_text() or ""

    f = {}

    for top, wds in wlines:
        left      = " ".join(w['text'] for w in wds if w['x1'] <= 370).strip()
        right     = " ".join(w['text'] for w in wds if w['x0'] >= 380).strip()
        far_left  = " ".join(w['text'] for w in wds if w['x0'] <  200).strip()
        far_right = " ".join(w['text'] for w in wds if w['x0'] >= 380).strip()

        for pat, key in [
            (r"INVOICE #\s+(\S+)",          "INVOICE_NUMBER"),
            (r"INVOICE DATE:\s+(\S+)",       "INVOICE_DATE"),
            (r"PAYMENT DUE BY:\s+(\S+)",     "PAYMENT_DUE_BY"),
            (r"PRODUCT HELD UNTIL:\s+(\S+)", "PRODUCT_HELD_UNTIL"),
            (r"VENDOR #\s+(\S+)",            "VENDOR_NUMBER"),
            (r"A/P #\s+(\S+)",              "AP_NUMBER"),
        ]:
            m = re.search(pat, left)
            if m: f[key] = m.group(1)

        if "DEA #:" in right:
            m = re.search(r"DEA #:\s+(\S+)", right)
            if m: f["VENDOR_DEA"] = m.group(1)
        if "REMIT TO:" in right:   f["REMIT_TO"]       = right.replace("REMIT TO:", "").strip()
        if "PSASRETURNS" in right: f["REMIT_EMAIL"]    = right
        if "POLLOCK" in right:     f["REMIT_ADDRESS1"] = right
        if "CONROE" in right:      f["REMIT_ADDRESS2"] = right

        if "BILL TO:" in far_left:      f["BILL_TO_NAME"]     = far_left.replace("BILL TO:", "").strip()
        if "SHIP TO:" in far_right:     f["SHIP_TO_NAME"]     = far_right.replace("SHIP TO:", "").strip()
        if "MACARTHUR" in far_left:     f["BILL_TO_ADDRESS1"] = far_left
        if "HARRIS RD" in far_right:    f["SHIP_TO_ADDRESS1"] = far_right
        if "MAWAH" in far_left:         f["BILL_TO_ADDRESS2"] = far_left
        if "LIBERTYVILLE" in far_right: f["SHIP_TO_ADDRESS2"] = far_right
        if "DEA: RQ" in far_right:
            m = re.search(r"DEA:\s+(\S+)", far_right)
            if m: f["SHIP_TO_DEA"] = m.group(1)

    m = re.search(r"WEB ACCESS KEY:\s+(\S+)", text)
    if m: f["WEB_ACCESS_KEY"] = m.group(1)

    keys = [
        "INVOICE_NUMBER", "INVOICE_DATE", "PAYMENT_DUE_BY", "PRODUCT_HELD_UNTIL",
        "VENDOR_NUMBER", "AP_NUMBER", "VENDOR_DEA", "WEB_ACCESS_KEY",
        "BILL_TO_NAME", "BILL_TO_ADDRESS1", "BILL_TO_ADDRESS2",
        "SHIP_TO_NAME", "SHIP_TO_ADDRESS1", "SHIP_TO_ADDRESS2", "SHIP_TO_DEA",
        "REMIT_TO", "REMIT_EMAIL", "REMIT_ADDRESS1", "REMIT_ADDRESS2",
    ]
    return pd.DataFrame([{"FIELD": k, "VALUE": f.get(k, "")} for k in keys])


# ==========================================================
# SHEET 2 — PRODUCT LINE ITEMS
# ==========================================================
_ROW_END = re.compile(r"\d*\.\d+\s+\d*\.\d+\s*$")
_ROW_PAT = re.compile(
    r"(?:(?P<prefix>[A-Z]{2})\s+)?(?P<ndc>\d{10,11})\s+(?P<body>.*?)"
    r"(?P<unit>\d*\.\d+)\s+(?P<extended>\d*\.\d+)\s*$",
    re.DOTALL
)
_SKIP = re.compile(
    r"(DESCRIPTION|NDC/UPC|F/P/E\s*=>|Sub-Total|Total\s|Piece|INVOICE|"
     r"PHARMACEUTICAL|MCKESSON|INMAR|DEA#|BILL TO|SHIP TO|PAYMENT|"
     r"PRODUCT HELD|VENDOR|REMIT|RETURNED|These products|Invoice can|"
     r"using WEB|=====|----)",
    re.I
)


def smart_split(body):
    parts = body.split()
    exp = lot = fpe = qty = partial = ""

    if parts and parts[-1] == "%":
        parts.pop()
    elif parts and re.fullmatch(r"\d+%", parts[-1]):
        partial = parts.pop()

    if parts and re.fullmatch(r"\d+(\.\d+)?", parts[-1]):
        qty = parts.pop()

    if parts and re.fullmatch(r"[FPE]", parts[-1]):
        fpe = parts.pop()

    if parts and re.fullmatch(r"\d{2}/\d{2}/\d{4}|unknown", parts[-1], re.I):
        exp = parts.pop()

    if parts and re.fullmatch(r"[A-Z0-9]{2,12}", parts[-1], re.I) \
              and re.search(r"\d", parts[-1]):
        lot = parts.pop()
    elif parts and parts[-1].lower() == "unknown":
        lot = parts.pop()

    return " ".join(parts), lot, exp, fpe, qty, partial


def _emit(buf, rows):
    m = _ROW_PAT.search(buf)
    if not m:
        return
    desc, lot, exp, fpe, qty, partial = smart_split(m.group("body").strip())
    rows.append({
        "PREFIX":        m.group("prefix") or "",
        "NDC":           m.group("ndc"),
        "DESCRIPTION":   desc,
        "LOT":           lot,
        "EXP_DATE":      exp,
        "F_P_E":         fpe,
        "QTY":           qty,
        "PARTIAL_PCT":   partial,
        "UNIT_COST":     m.group("unit"),
        "EXTENDED_COST": m.group("extended"),
    })


def parse_items(pdf_path):
    rows, buf = [], ""

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue
            for line in text.split("\n"):
                line = line.strip()
                if not line or _SKIP.search(line):
                    continue
                is_new = bool(re.match(r"^(?:[A-Z]{2}\s+)?\d{10,11}\s", line))
                if is_new:
                    if buf: _emit(buf, rows)
                    buf = line
                elif buf:
                    buf += " " + line
                    continue
                if buf == line and _ROW_END.search(buf):
                    _emit(buf, rows)
                    buf = ""

    if buf:
        _emit(buf, rows)

    return pd.DataFrame(rows)


# ==========================================================
# SHEET 3 — SUMMARY TOTALS
# ==========================================================
def parse_summary(pdf_path):
    rows = []

    with pdfplumber.open(pdf_path) as pdf:
        p1_text = pdf.pages[0].extract_text() or ""
        last_text = ""
        for pg in pdf.pages:
            t = pg.extract_text()
            if t: last_text = t

    for label, pat in [
        ("Regular Piece Processed Value",   r"Regular Piece Processed Value\s+(\S+)\s+(\S+)\s+(\S+)"),
        ("State Rtn Piece Processed Value", r"State Rtn Piece Processed Val\s+(\S+)\s+(\S+)\s+(\S+)"),
        ("Regular Pieces Processed",        r"Regular Pieces Processed\s+(\S+)\s+(\S+)\s+(\S+)"),
        ("State Rtn Pieces Processed",      r"State Rtn Pieces Processed\s+(\S+)\s+(\S+)\s+(\S+)"),
        ("Piece Fee per Piece",             r"Piece Fee per Piece\s+(\S+)\s+(\S+)"),
        ("Piece Processing Fee",            r"Piece Processing Fee\s+(\S+)\s+(\S+)\s+(\S+)"),
        ("Total Due",                       r"Total Due\s+(\S+)\s+(\S+)\s+(\S+)"),
    ]:
        m = re.search(pat, p1_text)
        if m:
            g = m.groups()
            rows.append({
                "DESCRIPTION": label,
                "CONTROLS":    g[0],
                "RX":          g[1] if len(g) > 1 else "",
                "TOTAL":       g[2] if len(g) > 2 else (g[1] if len(g) > 1 else g[0]),
            })

    for line in last_text.split("\n"):
        if "Piece Processing Fee @" in line:
            m = re.search(r"@ (.+?)\s+(\$[\d.]+)", line)
            if m:
                rows.append({"DESCRIPTION": f"Processing Fee ({m.group(1)})",
                             "CONTROLS": "", "RX": "", "TOTAL": m.group(2)})
        if re.match(r"\s*Sub-Total\s+\$", line):
            m = re.search(r"Sub-Total\s+(\$[\d.]+)", line)
            if m:
                rows.append({"DESCRIPTION": "Sub-Total",
                             "CONTROLS": "", "RX": "", "TOTAL": m.group(1)})
        if re.match(r"\s*Total Due\s+\$", line):
            m = re.search(r"Total Due\s+(\$[\d.]+)", line)
            if m:
                rows.append({"DESCRIPTION": "TOTAL DUE (FINAL)",
                             "CONTROLS": "", "RX": "", "TOTAL": m.group(1)})

    return pd.DataFrame(rows)


# ==========================================================
# SHEET 4 — FULL RAW TEXT
# ==========================================================
def parse_raw(pdf_path):
    rows = []
    with pdfplumber.open(pdf_path) as pdf:
        for pg_no, pg in enumerate(pdf.pages, 1):
            text = pg.extract_text()
            if not text:
                continue
            for ln_no, line in enumerate(text.split("\n"), 1):
                line = line.strip()
                if line:
                    rows.append({"PAGE": pg_no, "LINE_NO": ln_no, "TEXT": line})
    return pd.DataFrame(rows)


# ==========================================================
# EXCEL FORMATTING HELPER
# ==========================================================
def format_sheet(ws, col_widths):
    HDR_FILL = PatternFill("solid", fgColor="1F4E79")
    ALT_FILL = PatternFill("solid", fgColor="D6E4F0")
    WHT_FILL = PatternFill("solid", fgColor="FFFFFF")
    HDR_FONT = Font(bold=True, color="FFFFFF", size=11)
    NRM_FONT = Font(size=10)
    CENTER   = Alignment(horizontal="center", vertical="center", wrap_text=True)
    LEFT     = Alignment(horizontal="left",   vertical="center", wrap_text=True)
    thin     = Side(style="thin", color="BBBBBB")
    BDR      = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.fill      = HDR_FILL
        cell.font      = HDR_FONT
        cell.alignment = CENTER
        cell.border    = BDR

    for ri, row in enumerate(ws.iter_rows(min_row=2), 2):
        fill = ALT_FILL if ri % 2 == 0 else WHT_FILL
        for cell in row:
            cell.fill      = fill
            cell.font      = NRM_FONT
            cell.alignment = LEFT
            cell.border    = BDR

    for col, width in col_widths.items():
        ws.column_dimensions[col].width = width

    ws.freeze_panes = "A2"


# ==========================================================
# MAIN — AUTO-DETECT ALL PDFs AND PROCESS EACH ONE
# ==========================================================
pdf_files = glob.glob(os.path.join(PDF_DIR, "*.pdf"))

if not pdf_files:
    print(f"⚠ No PDF files found in: {PDF_DIR}")
    exit()

print(f"Found {len(pdf_files)} PDF(s) to process...\n")

for PDF_PATH in pdf_files:
    filename  = os.path.basename(PDF_PATH)
    # ✅ EXCEL_OUT is built here inside the loop — points to a FILE not a folder
    EXCEL_OUT = os.path.join(EXCEL_DIR, filename.replace(".pdf", "_COMPLETE.xlsx"))

    print(f"📄 Processing: {filename}")

    print("  Parsing Invoice Header...")
    df_header  = parse_header(PDF_PATH)

    print("  Parsing Product Line Items...")
    df_items   = parse_items(PDF_PATH)

    print("  Parsing Summary Totals...")
    df_summary = parse_summary(PDF_PATH)

    print("  Parsing Full Raw Text...")
    df_raw     = parse_raw(PDF_PATH)

    print(f"  Results:")
    print(f"    INVOICE_HEADER     : {len(df_header)} fields")
    print(f"    PRODUCT_LINE_ITEMS : {len(df_items)} rows")
    print(f"    SUMMARY_TOTALS     : {len(df_summary)} rows")
    print(f"    FULL_RAW_TEXT      : {len(df_raw)} lines")

    # Write all 4 sheets
    with pd.ExcelWriter(EXCEL_OUT, engine="openpyxl") as writer:
        df_header.to_excel( writer, index=False, sheet_name="INVOICE_HEADER")
        df_items.to_excel(  writer, index=False, sheet_name="PRODUCT_LINE_ITEMS")
        df_summary.to_excel(writer, index=False, sheet_name="SUMMARY_TOTALS")
        df_raw.to_excel(    writer, index=False, sheet_name="FULL_RAW_TEXT")

    # Apply formatting
    wb = load_workbook(EXCEL_OUT)
    format_sheet(wb["INVOICE_HEADER"],     {"A": 25, "B": 45})
    format_sheet(wb["PRODUCT_LINE_ITEMS"], {"A": 8,  "B": 14, "C": 32, "D": 12,
                                             "E": 12, "F": 7,  "G": 8,  "H": 12,
                                             "I": 11, "J": 15})
    format_sheet(wb["SUMMARY_TOTALS"],     {"A": 35, "B": 14, "C": 14, "D": 14})
    format_sheet(wb["FULL_RAW_TEXT"],      {"A": 6,  "B": 8,  "C": 95})
    wb.save(EXCEL_OUT)

    print(f"  ✔ Saved: {EXCEL_OUT}\n")

print("✅ ALL PDFs processed successfully!")