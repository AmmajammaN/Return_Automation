import tabula
import pandas as pd
import os

PDF_DIR = "D:\gcw\development_and_coding\python\New folder\ai_pharma\pdf"
EXCEL_DIR = "D:\gcw\development_and_coding\python\New folder\ai_pharma\excel"

os.makedirs(EXCEL_DIR, exist_ok=True)

def extract_tables(pdf_path):
    """
    Try lattice first (best for invoices),
    fallback to stream if needed
    """
    try:
        tables = tabula.read_pdf(
            pdf_path,
            pages="all",
            multiple_tables=True,
            lattice=True
        )
        if tables:
            return tables
    except:
        pass

    # Fallback
    tables = tabula.read_pdf(
        pdf_path,
        pages="all",
        multiple_tables=True,
        stream=True
    )
    return tables


for file in os.listdir(PDF_DIR):
    if file.lower().endswith(".pdf"):
        pdf_path = os.path.join(PDF_DIR, file)
        excel_path = os.path.join(
            EXCEL_DIR, file.replace(".pdf", ".xlsx")
        )

        print(f"Processing: {file}")

        tables = extract_tables(pdf_path)

        if tables and len(tables) > 0:
            with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
                for i, df in enumerate(tables):
                    df.dropna(how="all", inplace=True)
                    df.to_excel(
                        writer,
                        sheet_name=f"Table_{i+1}",
                        index=False
                    )

            print(f"✔ Saved: {excel_path}")
        else:
            print("⚠ No tables detected")

print("✅ PDF → Excel completed successfully")
