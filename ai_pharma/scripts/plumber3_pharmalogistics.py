#code for pharmalogistics pdf

import pdfplumber
import pandas as pd
import os
import re

PDF_PATH = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\pdf\Debit Memo From PHARMA LOGISTICS.pdf"
EXCEL_DIR = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\excel"
os.makedirs(EXCEL_DIR, exist_ok=True)

excel_path = os.path.join(EXCEL_DIR, "Debit_Memo_Pharma_Logistics.xlsx")

ITEM_START = re.compile(r"^\d{11}\s+")  # NDC
LINE_END = re.compile(r"\*\s*\d+$")     # * 1, * 2 ...

rows = []
buffer = []
memo_number = ""

with pdfplumber.open(PDF_PATH) as pdf:
    for page in pdf.pages:
        text = page.extract_text()
        if not text:
            continue

        for line in text.split("\n"):
            line = line.strip()

            # Capture Debit Memo Number
            if "Debit Memo #" in line:
                m = re.search(r"Debit Memo #\s*(\w+)", line)
                if m:
                    memo_number = m.group(1)

            # Skip headers
            if line.startswith("NDC #") or "WAC" in line:
                continue

            # Detect item start
            if ITEM_START.match(line):
                if buffer:
                    rows.append(" ".join(buffer))
                buffer = [line]
            elif buffer:
                buffer.append(line)

            # Detect item end
            if buffer and LINE_END.search(line):
                rows.append(" ".join(buffer))
                buffer = []

# Parse buffered rows
data = []

for raw in rows:
    try:
        ndc = re.search(r"\b\d{11}\b", raw).group()
        lot = re.search(r"\b[A-Z0-9]{5,10}\b", raw).group()
        exp = re.search(r"\d{2}/\d{2}/\d{4}", raw).group()
        wac = re.search(r"\b\d+\.\d+\b", raw).group()
        amount = re.search(r"\$\d+\.\d+", raw).group().replace("$", "")
        line_no = re.search(r"\*\s*(\d+)", raw).group(1)

        qty_match = re.findall(r"\b\d+\b", raw)
        qty = qty_match[2] if len(qty_match) > 2 else ""

        # Product text cleanup
        product = raw.replace(ndc, "")
        product = re.sub(r"\b\d{2}/\d{2}/\d{4}.*", "", product)
        product = product.replace(lot, "").strip()

        data.append({
            "DEBIT MEMO #": memo_number,
            "NDC": ndc,
            "PRODUCT": product,
            "QTY": qty,
            "LOT#": lot,
            "EXP DATE": exp,
            "WAC PRICE": wac,
            "AMOUNT": amount,
            "LINE #": line_no
        })

    except Exception:
        data.append({
            "DEBIT MEMO #": memo_number,
            "RAW_TEXT": raw
        })

df = pd.DataFrame(data)

# Write Excel safely
base, ext = os.path.splitext(excel_path)
if os.path.exists(excel_path):
    excel_path = base + "_new" + ext

df.to_excel(excel_path, index=False)
print(f"✔ Saved: {excel_path}")
