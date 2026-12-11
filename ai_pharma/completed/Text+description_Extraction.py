import pdfplumber
import pandas as pd
import os
import re

PDF_DIR = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\pdf"
EXCEL_DIR = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\excel"
os.makedirs(EXCEL_DIR, exist_ok=True)

# ==========================================================
# INMAR ITEM PARSER (UNCHANGED – WORKING)
# ==========================================================
ROW_END = re.compile(r"\s(\d+\.\d+|\.\d+)\s+(\d+\.\d+|\.\d+)$")
NDC_RE = re.compile(r"(?:MS|NC)?\s*(\d{10,11})")

def normalize_decimal(val):
    return "0" + val if val.startswith(".") else val

def parse_inmar_items(pdf_path):
    rows = []
    buffer = ""

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue

            for line in text.split("\n"):
                line = line.strip()

                if not line or "RX PRODUCT" in line or line.startswith("NDC"):
                    continue

                if NDC_RE.search(line):
                    buffer = line
                elif buffer:
                    buffer += " " + line

                if buffer and ROW_END.search(buffer):
                    m = ROW_END.search(buffer)
                    core = buffer[:m.start()].strip()

                    ndc_m = NDC_RE.search(core)
                    if ndc_m:
                        rows.append({
                            "RAW_ITEM_TEXT": buffer,
                            "NDC": ndc_m.group(1),
                            "UNIT_COST": normalize_decimal(m.group(1)),
                            "EXTENDED_COST": normalize_decimal(m.group(2))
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
    excel_path = os.path.join(EXCEL_DIR, file.replace(".pdf", "_FULL.xlsx"))

    print(f"\nExtracting EVERYTHING from: {file}")

    all_lines = []
    all_words = []
    all_tables = []
    items = []

    with pdfplumber.open(pdf_path) as pdf:
        for page_no, page in enumerate(pdf.pages, start=1):

            # ---------- FULL TEXT LINES ----------
            text = page.extract_text()
            if text:
                for line_no, line in enumerate(text.split("\n"), start=1):
                    line = line.strip()
                    if line:
                        all_lines.append({
                            "PAGE": page_no,
                            "LINE_NO": line_no,
                            "TEXT": line
                        })

            # ---------- WORD-LEVEL EXTRACTION ----------
            words = page.extract_words(use_text_flow=True)
            for w in words:
                all_words.append({
                    "PAGE": page_no,
                    "WORD": w["text"],
                    "X0": w["x0"],
                    "X1": w["x1"],
                    "TOP": w["top"],
                    "BOTTOM": w["bottom"]
                })

            # ---------- TABLE EXTRACTION ----------
            tables = page.extract_tables()
            for table_index, table in enumerate(tables, start=1):
                for row in table:
                    all_tables.append({
                        "PAGE": page_no,
                        "TABLE_NO": table_index,
                        "ROW": " | ".join(cell or "" for cell in row)
                    })

    # ---------- PARSED ITEMS ----------
    items = parse_inmar_items(pdf_path)

    # ======================================================
    # WRITE EXCEL
    # ======================================================
    with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:

        if all_lines:
            pd.DataFrame(all_lines).to_excel(
                writer, index=False, sheet_name="FULL_TEXT_LINES"
            )

        if all_words:
            pd.DataFrame(all_words).to_excel(
                writer, index=False, sheet_name="WORDS"
            )

        if all_tables:
            pd.DataFrame(all_tables).to_excel(
                writer, index=False, sheet_name="TABLES_RAW"
            )

        if items:
            pd.DataFrame(items).to_excel(
                writer, index=False, sheet_name="ITEMS_PARSED"
            )

    print(f"✔ EVERYTHING saved to: {excel_path}")

print("\n✅ FULL PDF FORENSIC EXTRACTION COMPLETE")
