import tabula
import pandas as pd
import os
import re

PDF_DIR = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\pdf"
EXCEL_DIR = r"D:\gcw\development_and_coding\python\New folder\ai_pharma\excel"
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
           # multiple_tables=True,
            lattice=True,
            #stream=True,
           # guess=False,
            #area=(250, 20, 760, 580),
            #columns=[120, 350, 400, 480, 540, 590, 640, 700],
            #multiple_tables=True

        )
        if tables:
            return tables
           
    except Exception:
        pass

    # Fallback to stream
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
                    # Clean empty rows first
                    df = df.dropna(how="all")
                    #print(f"\nTable {i} shape:", df.shape)
                for col in df.columns:
                    print(col)
                    print(df.columns)
                   # print(df.head(1))
                    df = df[~df.apply(
                lambda r: r.astype(str).str.contains("UNIT|COST|EXTENDED", case=False).any(),
                axis=1)]
                    
                   
                    # Identify tables by column count
                    if df.shape[1] == 9:
                        df_items = df
                        df_items.columns = [
                            "NDC/UPC",
                            "Description",
                            "LOT#",
                            "EXP. DATE",
                            "F/P/E",
                            "QTY",
                            "PARTIAL",
                            "UNIT COST",
                            "EXTENDED COST"
                        ]
                        import re

                        def extract_lot_from_end(text):
                            match = re.search(r"\b([A-Z0-9\-]{4,12})$", text)
                            return match.group(1) if match else None

                            #df["LOT#"] = df[" "].fillna(
                            #df["Description"].apply(extract_lot_from_end)
                            #)
                            df["LOT#"] = df["Description"].str.split().str[-10]
                   
                        df_items.to_excel(
                    
                            writer,
                            sheet_name=f"Items_{i+1}",
                            index=False
                        )

                    elif df.shape[1] == 4:
                        df_header = df
                        df_header.to_excel(
                            writer,
                            sheet_name=f"Header_{i+1}",
                            index=False
                        )

                    else:
                        # Any other unexpected table
                        df.to_excel(
                            writer,
                            sheet_name=f"Table_{i+1}",
                            index=False
                        )
               # print("Shape:", df.shape)
                    #print(df.head(3))      
                  #

            print(f"✔ Saved: {excel_path}")
        else:
            print("⚠ No tables detected")

print("✅ PDF → Excel completed successfully")