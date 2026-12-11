import tabula
import pandas as pd
import os
import jpype

PDF_DIR = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\pdf"
EXCEL_DIR = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\excel"

os.makedirs(EXCEL_DIR, exist_ok=True)

for file in os.listdir(PDF_DIR):
    if file.lower().endswith(".pdf"):
        pdf_path = os.path.join(PDF_DIR, file)
        excel_path = os.path.join(
            EXCEL_DIR, file.replace(".pdf", ".xlsx")
        )

        print(f"Processing: {file}")

        # Extract all tables from PDF
        tables = tabula.read_pdf(
            pdf_path,
            pages="all",
            multiple_tables=True,
            lattice=True
        )

        if tables:
            with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
                for i, df in enumerate(tables):
                    df.to_excel(
                        writer,
                        sheet_name=f"Table_{i+1}",
                        index=False
                    )

            print(f"Saved: {excel_path}")
        else:
            print("No tables found.")

print("✅ PDF to Excel conversion completed")
