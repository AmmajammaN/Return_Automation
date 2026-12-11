import pdfplumber
import os
PDF_DIR = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\pdf"
EXCEL_DIR = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\excel"
full_text = []


for file in os.listdir(PDF_DIR):
    if file.lower().endswith(".pdf"):
        pdf_path = os.path.join(PDF_DIR, file)
        excel_path = os.path.join(
            EXCEL_DIR, file.replace(".pdf", ".xlsx")
        )

with pdfplumber.open(pdf_path) as pdf:
    for page in pdf.pages:
        words = page.extract_words(use_text_flow=True)
        text_lines = [w["text"] for w in words if w["top"] < 400]  # exclude table zone
        full_text.append(" ".join(text_lines))

text_output = "\n".join(full_text)
print(text_output)