import pdfplumber
import pandas as pd
import os
from copy import copy
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from datetime import datetime,timedelta
import re
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule

def round_money(value):
    try:
        return float(
            Decimal(str(value)).quantize(
                Decimal("0.01"),
                rounding=ROUND_HALF_UP
            )
        )
    except (InvalidOperation, TypeError, ValueError):
        return value

def multiply_money(unit_price, quantity):
    try:
        product = Decimal(str(unit_price)) * Decimal(str(quantity))
        if not product.is_finite():
            return ""
        return float(
            product.quantize(
                Decimal("0.01"),
                rounding=ROUND_HALF_UP
            )
        )
    except (InvalidOperation, TypeError, ValueError):
        return ""

def customer_unit_costs(frame):
    unit_costs = pd.Series(float("nan"), index=frame.index, dtype=float)
    for column in ("UNIT_PRICE", "UNIT COST"):
        if column in frame.columns:
            values = pd.to_numeric(
                frame[column]
                .astype(str)
                .str.replace(r"[$,]", "", regex=True)
                .str.strip(),
                errors="coerce"
            )
            unit_costs = values.combine_first(unit_costs)
    return unit_costs

def parse_date_value(value):
    if value is None or pd.isna(value):
        return pd.NaT

    if pd.api.types.is_number(value):
        if value <= 0:
            return pd.NaT
        parsed_date = pd.to_datetime(
            value,
            unit="D",
            origin="1899-12-30",
            errors="coerce"
        )
    else:
        date_text = str(value).strip()
        if not date_text:
            return pd.NaT

        date_formats = (
            "%m/%d/%Y",
            "%m/%d/%y",
            "%m-%d-%Y",
            "%m-%d-%y",
            "%Y-%m-%d",
            "%Y/%m/%d",
            "%Y%m%d",
        )
        parsed_date = pd.NaT
        for date_format in date_formats:
            parsed_date = pd.to_datetime(
                date_text,
                format=date_format,
                errors="coerce"
            )
            if not pd.isna(parsed_date):
                break

        if pd.isna(parsed_date):
            day_first_match = re.match(
                r"^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$",
                date_text
            )
            if day_first_match and int(day_first_match.group(1)) > 12:
                day_first_format = (
                    "%d/%m/%Y"
                    if len(day_first_match.group(3)) == 4
                    else "%d/%m/%y"
                )
                normalized_date_text = date_text.replace("-", "/")
                parsed_date = pd.to_datetime(
                    normalized_date_text,
                    format=day_first_format,
                    errors="coerce"
                )
            else:
                parsed_date = pd.to_datetime(date_text, errors="coerce")

    if pd.isna(parsed_date):
        return pd.NaT
    if parsed_date.tz is not None:
        parsed_date = parsed_date.tz_localize(None)
    return parsed_date.normalize()

def set_excel_date(cell, value):
    if value is None or pd.isna(value) or not str(value).strip():
        cell.value = ""
        return

    parsed_date = pd.to_datetime(value, errors="coerce")
    if pd.isna(parsed_date):
        print(f"Could not convert {cell.coordinate} value to a date: {value!r}")
        return

    cell.value = datetime(
        parsed_date.year,
        parsed_date.month,
        parsed_date.day
    )
    cell.number_format = "mm/dd/yyyy"

def sum_money(values):
    total = Decimal("0")
    for value in values:
        if pd.isna(value) or str(value).strip() == "":
            continue
        try:
            total += Decimal(str(value).replace("$", "").replace(",", "").strip())
        except (InvalidOperation, TypeError, ValueError):
            continue
    return round_money(total)

# PATHS
PDF_DIR = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf"
EXCEL_DIR = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\excel"
LOOKUP_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Contract_Pricing.xlsx"
SALES_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Sales_Data.xlsx"
BOOK2_FILE = os.path.join(PDF_DIR, "Book2.xlsx")
MCKESSON_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Mckesson_SalesData.xlsx"
CENCORA_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Cencora_SalesData.xlsx"
OTB_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\OTB.xlsx"
STANDARD_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Standard_Pricing.xlsx"
DOSAGE_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Dosage_information.xlsx"
COLD_STORAGE_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Cold_Storage.xlsx"
CARDINAL_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Cardinal_SalesData.xlsx"
PREFIX_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Prefix.xlsx"
os.makedirs(EXCEL_DIR, exist_ok=True)
# FUNCTIONS
def extract_prefix_from_filename(file_name):
    try:
        # CLEAN FILE NAME
        file_name = (
            str(file_name)
            .upper()
            .replace(".PDF", "")
            .strip()
        )

        print(f"\nProcessing File : {file_name}")
        # REMOVE DM#
        cleaned_name = re.sub(
            r'^DM#',
            '',
            file_name
        )
        
        # PREFIX PATTERNS
        prefix_patterns = [
            # NUMERIC PREFIX
            # Example : 0536151674
            r'^(\d{3})',
            # LETTER PREFIX
            # Example : CVS261300438513
            # Example : CHI0226138015
            # Example : PMR0426479938
            r'^([A-Z]{2,5})',
        ]
        # EXTRACT PREFIX
        for pattern in prefix_patterns:
            match = re.match(pattern, cleaned_name)
            if match:
                prefix = match.group(1).strip()
                print(f"Extracted Prefix : {prefix}")
                return prefix
        print("Prefix not found")
        return ""
    except Exception as e:
        print(
            f"Error extracting prefix : {e}"
        )
        return ""


def get_group_from_prefix(prefix):
    try:
        if not prefix:
            return {}

        prefix = str(prefix).strip().upper()

        # Normalize prefixes in the Excel sheet
        available_prefixes = (
            prefix_df["Prefix"]
            .fillna("")
            .astype(str)
            .str.strip()
            .str.upper()
        )

        # Try prefix lengths: 5, 4, then 3
        for length in [5, 4, 3]:
            if len(prefix) < length:
                continue

            current_prefix = prefix[:length]
            match = prefix_df[available_prefixes == current_prefix]

            if not match.empty:
                row = match.iloc[0]

                result = {
                    "Group": str(row.get("Group", "")).strip(),
                    "Pricing": str(row.get("Pricing", "")).strip(),
                    "Type of Customer": str(
                        row.get("Type of Customer", "")
                    ).strip()
                }

                print(f"Matched Prefix: {current_prefix}")
                print(f"Group: {result['Group']}")
                print(f"Pricing: {result['Pricing']}")
                print(f"Customer Type: {result['Type of Customer']}")

                return result

        # Preserve existing VAR special handling
        if prefix.startswith("VAR"):
            return {
                "Group": "CLARUSONE SOURCING SERVICES LLP",
                "Pricing": "CLARUSONE SOURCING SERVICES LLP",
                "Type of Customer": ""
            }

        print(f"Prefix not found in sheet: {prefix}")
        return {}

    except Exception as e:
        print("Error in get_group_from_prefix:", e)
        return {}

    try:
        if prefix is None:
            return {}

        prefix = str(prefix).strip().upper()

        if not prefix or prefix in ("NAN", "NONE"):
            return {}

        # Normalize the Prefix column
        normalized_prefix = (
            prefix_df["Prefix"]
            .fillna("")
            .astype(str)
            .str.strip()
            .str.upper()
        )

        match = prefix_df[normalized_prefix == prefix]

        if match.empty:
            if prefix == "VAR":
                return {
                    "Group": "CLARUSONE SOURCING SERVICES LLP",
                    "Pricing": "CLARUSONE SOURCING SERVICES LLP",
                    "Type of Customer": ""
                }

            print(f"Prefix not found in sheet: {prefix}")

            # Debug: display available prefixes
     
            return {}

        row = match.iloc[0]

        result = {
            "Group": str(row.get("Group", "")).strip()
                     if row.get("Group") is not None else "",
            "Pricing": str(row.get("Pricing", "")).strip()
                       if row.get("Pricing") is not None else "",
            "Type of Customer": str(row.get("Type of Customer", "")).strip()
                                if row.get("Type of Customer") is not None else ""
        }

        print(f"Prefix matched: {prefix}")
        print(f"Group: {result['Group']}")
        print(f"Pricing: {result['Pricing']}")
        print(f"Customer Type: {result['Type of Customer']}")

        return result

    except Exception as e:
        print("Error in get_group_from_prefix:", e)
        return {}

def get_contract_owner_and_mop(pricing_value, group_value):
    pricing_lines = [
        re.sub(r"^\s*\d+\s*[.)]\s*", "", line).strip()
        for line in str(pricing_value).splitlines()
        if line.strip() and line.strip().lower() not in {"nan", "none"}
    ]
    pricing_lines = [
        line for line in pricing_lines
        if not re.search(
            r"\b(?:IF\s+NOT\s+FOUND|THEN\s+STANDARD)\b",
            line,
            re.IGNORECASE
        )
    ]
    if not pricing_lines:
        return "", ""

    pricing_line = next(
        (
            line
            for line in pricing_lines
            if re.search(r"\b(?:INDIRECT|DIRECT)\b", line, re.IGNORECASE)
        ),
        pricing_lines[0]
    )
    mode_match = re.search(r"\b(INDIRECT|DIRECT)\b", pricing_line, re.IGNORECASE)
    mop = mode_match.group(1)[0].upper() if mode_match else ""
    if mode_match:
        owner_text = re.sub(
            r"\b(?:CONTRACT|PRICING|PRICE)\b",
            "",
            pricing_line[:mode_match.start()],
            flags=re.IGNORECASE
        ).strip(" -:")
        if not owner_text:
            owner_text = str(group_value).strip()
        owner_key = re.sub(r"[^A-Z0-9]", "", owner_text.upper())
    else:
        owner_word = re.match(r"[A-Z0-9]+", pricing_line, re.IGNORECASE)
        owner_key = (
            re.sub(r"[^A-Z0-9]", "", owner_word.group(0).upper())
            if owner_word
            else ""
        )
    return owner_key, mop

def get_contract_pricing_comment(pricing_value, group_value):
    pricing_lines = [
        re.sub(r"^\s*\d+\s*[.)]\s*", "", line).strip()
        for line in str(pricing_value).splitlines()
        if line.strip() and line.strip().lower() not in {"nan", "none"}
    ]
    contract_pricing_line = next(
        (
            line for line in pricing_lines
            if not re.search(
                r"\b(?:IF\s+NOT\s+FOUND|THEN\s+STANDARD)\b",
                line,
                re.IGNORECASE
            )
        ),
        ""
    )
    if contract_pricing_line:
        return contract_pricing_line

    _, mop = get_contract_owner_and_mop(pricing_value, group_value)
    owner_name = str(group_value).strip() or "Contract"
    return f"{owner_name} - {mop}" if mop else owner_name
    
def extracted_invoice_date_from_pdf(pdf_path):
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages[:3]:  # scan first few pages
            text = page.extract_text()
            if not text:
                continue
            # Multiple patterns (robust)
            patterns = [
                r"Invoice\s*Date\s*[:\-]?\s*(\d{2}[/-]\d{2}[/-]\d{4})",
                r"Date\s*[:\-]?\s*(\d{2}[/-]\d{2}[/-]\d{4})",
                r"(\d{2}/\d{2}/\d{4})"  # fallback
            ]
            for pattern in patterns:
                match = re.search(pattern, text, re.IGNORECASE)
                if match:
                    return match.group(1)
    return ""
# LOAD PREFIX FILE
prefix_df = pd.read_excel(PREFIX_FILE)
prefix_df.columns = prefix_df.columns.str.strip()
prefix_df["Prefix"] = prefix_df["Prefix"].astype(str).str.strip().str.upper()
prefix_df["Group"] = prefix_df["Group"].astype(str).str.strip().str.upper()
prefix_df["Pricing"] = prefix_df["Pricing"].astype(str).str.strip()
prefix_df["Type of Customer"] = prefix_df["Type of Customer"].astype(str).str.strip()
# LOAD LOOKUP FILE
lookup_workbook = pd.ExcelFile(LOOKUP_FILE)
lookup_sheet = (
    "Sheet1"
    if "Sheet1" in lookup_workbook.sheet_names
    else lookup_workbook.sheet_names[0]
)
lookup_raw = pd.read_excel(
    LOOKUP_FILE,
    sheet_name=lookup_sheet,
    header=None
)
lookup_header_row = next(
    (
        row_index
        for row_index, row in lookup_raw.iterrows()
        if any(
            "product" in re.sub(r"[^a-z0-9]", "", str(value).lower())
            and "ref" in re.sub(r"[^a-z0-9]", "", str(value).lower())
            for value in row
        )
    ),
    0
)
lookup_df = lookup_raw.iloc[lookup_header_row + 1:].copy()
lookup_df.columns = lookup_raw.iloc[lookup_header_row].tolist()
lookup_df.columns = lookup_df.columns.str.strip()
lookup_df.rename(columns={
    "Contract Owner Name": "Owner Name",
    "Product MOP": "MOP",
    "Contract Product Price": "Price"
}, inplace=True)
lookup_df.rename(
    columns={
        column: "Product Ref Id"
        for column in lookup_df.columns
        if "product" in re.sub(r"[^a-z0-9]", "", str(column).lower())
        and "ref" in re.sub(r"[^a-z0-9]", "", str(column).lower())
    },
    inplace=True
)
lookup_df["Product Ref Id"] = lookup_df["Product Ref Id"].astype(str).str.strip()
lookup_df["Price"] = pd.to_numeric(
    lookup_df["Price"].astype(str).str.replace("$", "", regex=False).str.strip(),
    errors="coerce"
)
lookup_df["Owner Name"] = lookup_df["Owner Name"].astype(str).str.strip().str.upper()
lookup_df["NDC_MATCH"] = (
    lookup_df["Product Ref Id"]
    .astype(str)
    .str.replace(r"\D", "", regex=True)
    .str.strip()
)
# DATE CLEANING
lookup_df["Start Date"] = pd.to_datetime(
    lookup_df["Start Date"], errors="coerce"
)
lookup_df["End Date"] = pd.to_datetime(
    lookup_df["End Date"], errors="coerce"
)
# PROCESS FILES
for file in os.listdir(PDF_DIR):
    if file.startswith("~$"):
        continue
    if file.endswith(".pdf"):
        # PREFIX DETAILS
        prefix_value = extract_prefix_from_filename(file)
        prefix_details = get_group_from_prefix(prefix_value)
        # SAFE FALLBACKS
        group_value = str(
            prefix_details.get("Group", "")
        ).strip().upper()
        pricing_value = str(
            prefix_details.get("Pricing", "")
        ).strip().upper()
        customer_type = str(
            prefix_details.get("Type of Customer", "")
        ).strip().upper()
        print("Prefix :", prefix_value)
        print("Group :", group_value)
        print("Pricing :", pricing_value)
        print("Customer Type :", customer_type)  
        pdf_path = os.path.join(PDF_DIR, file)  
        # INVOICE DATE (FROM PDF)
        invoice_date_string = extracted_invoice_date_from_pdf(pdf_path)
        invoice_date = pd.to_datetime(
            invoice_date_string.replace("-", "/") if invoice_date_string else "",
            format="%m/%d/%Y",
            errors="coerce"
        )
        # Convert to MM/DD/YYYY string (for your contract_pricing filter)
        invoice_date_formatted = invoice_date.strftime("%m/%d/%Y") if not pd.isna(invoice_date) else ""        
        # Normalize
        def normalize_text(text):
            return re.sub(r'[^A-Z0-9]', '', str(text).upper())
        lookup_df["Owner Name Clean"] = lookup_df["Owner Name"].apply(normalize_text)
        
        group_clean = normalize_text(
            prefix_details.get("Group", "")
        )
        # group_clean = normalize_text(group_value)
        # CONTRACT PRICING FILTER (FINAL FIX)
        lookup_df["Owner Name"] = lookup_df["Owner Name"].str.upper().str.strip()
        filtered_lookup_df = lookup_df[
           lookup_df["Owner Name"].str.contains(str(group_value).strip(),na=False,regex=False   # THIS FIXES YOUR ERROR
            )&
            (lookup_df["Start Date"] <= invoice_date) &
            (lookup_df["End Date"] >= invoice_date)
        ].copy()
        # Fallback if no match
        if filtered_lookup_df.empty:
            print("No valid contract for date → using latest available")
            filtered_lookup_df = lookup_df[
                    lookup_df["Owner Name"]
                    .astype(str)
                    .str.upper()
                    .str.contains(
                        group_value,
                        na=False,
                        regex=False
                    )
                ].copy()            
            filtered_lookup_df["NDC_MATCH"] = (
            filtered_lookup_df["Product Ref Id"]
            .astype(str)
            .str.replace("-", "")
            .str.strip()
        )
        print(f"Rows after filter: {len(filtered_lookup_df)}")
# STANDARD LOOKUP FILE (ROBUST FIX)
standard_workbook = pd.ExcelFile(STANDARD_FILE)
standard_raw = pd.read_excel(
    STANDARD_FILE,
    sheet_name=standard_workbook.sheet_names[0],
    header=None
)
standard_header_row = next(
    (
        row_index
        for row_index, row in standard_raw.iterrows()
        if any("ndc" in str(value).lower() for value in row)
    ),
    0
)
standard_df = standard_raw.iloc[standard_header_row + 1:].copy()
standard_df.columns = standard_raw.iloc[standard_header_row].tolist()
standard_df.columns = standard_df.columns.str.strip()               # Normalize column names (VERY IMPORTANT)
ndc_columns = [col for col in standard_df.columns if "ndc" in str(col).lower()]
price_columns = [
    col for col in standard_df.columns
    if any(term in str(col).lower() for term in ["price", "pricing", "cost", "wac", "amount", "value"])
    and col not in ndc_columns
]
ndc_col = ndc_columns[0] if ndc_columns else standard_df.columns[0]
price_col = price_columns[0] if price_columns else standard_df.columns[1]
standard_df.rename(columns={                # Rename to standard names
    ndc_col: "NDC",
    price_col: "Standard Price"
}, inplace=True)
standard_df["NDC"] = standard_df["NDC"].astype(str).str.strip()     # Clean data
standard_df["Standard Price"] = (
    standard_df["Standard Price"]
    .astype(str)
    .str.replace("$", "", regex=False)
    .str.strip()
)
# SALES LOAD LOOKUP FILE (FIXED)
sales_df = pd.read_excel(SALES_FILE, sheet_name=0)
sales_df_batch_lookup = sales_df.copy()
sales_df_batch_lookup.columns = sales_df_batch_lookup.columns.str.strip()
try:
    book2_df = pd.read_excel(BOOK2_FILE, sheet_name=0)
    book2_df.columns = book2_df.columns.str.strip()
except (OSError, ValueError) as e:
    book2_df = pd.DataFrame()
    print("Book2 unavailable for invalid-lot validation:", e)
sales_df_gsv = sales_df.copy()
sales_df.columns = sales_df.columns.str.strip()             # Clean columns
sales_df.rename(columns={           # Rename correctly based on your sheet
    "NDC and Lot": "key",
    "Exp": "SAP Expiry Date"
}, inplace=True)
sales_df["key"] = sales_df["key"].astype(str).str.strip()       # Clean key
# MCKESSON SALES LOAD LOOKUP FILE (FIXED)
mck_df = pd.read_excel(MCKESSON_FILE, sheet_name=0)
mck_df.columns = mck_df.columns.str.strip()
mck_df.rename(columns={                 # Rename columns (adjust if needed)
    "NDC and Lot": "key"
}, inplace=True)
mck_df["key"] = mck_df["key"].astype(str).str.strip()
# Cencora SALES LOAD LOOKUP FILE (FIXED - ROBUST)
cencora_df = pd.read_excel(CENCORA_FILE, sheet_name=0)
cencora_df.columns = cencora_df.columns.str.strip()                 # Clean column names
key_col = None                                             # Auto-detect key column (VERY IMPORTANT) 
for col in cencora_df.columns:
    if "ndc" in col.lower() and "lot" in col.lower():
        key_col = col
        break
if not key_col:
    raise Exception("SAP NDC+LOT column found in Cencora file")
cencora_df.rename(columns={key_col: "key"}, inplace=True)                   # Rename dynamically
cencora_df["key"] = cencora_df["key"].astype(str).str.strip()                           # Clean key
# Cardinal SALES LOAD LOOKUP FILE (FIXED - ROBUST)
cardinal_df = pd.read_excel(CARDINAL_FILE, sheet_name=0)
cardinal_df.columns = cardinal_df.columns.str.strip()
key_col = None                                                      # Auto-detect key column (robust like Cencora)
for col in cardinal_df.columns: 
    if "ndc" in col.lower() and "lot" in col.lower():
        key_col = col
        break
if not key_col:
    raise Exception("NDC+LOT column not found in CARDINAL file")
cardinal_df.rename(columns={key_col: "key"}, inplace=True)
cardinal_df["key"] = cardinal_df["key"].astype(str).str.strip()
# CUSTOMER CONFIGURATION
CUSTOMER_CONFIG = {
    "CENCORA": {
        "keywords": [
            "cencora",
            "amerisource",
            "walgreens",
            "walgreen",
            "cgp"
        ],
        "sales_df": cencora_df,
        "sales_column": "Cencora Sales Verification",
        "owner_suffix": "CENCORA",
        "mop": "I"
    },
    "MCKESSON": {
        "keywords": [
            "mckesson",
            "@mckesson",
            "psas"
        ],
        "sales_df": mck_df,
        "sales_column": "Mckesson Sales Verification",
        "owner_suffix": "MCKESSON",
        "mop": "I"
    },
    "CARDINAL": {
        "keywords": [
            "cardinal",
            "cvs",
            "albertsons"
        ],
        "sales_df": cardinal_df,
        "sales_column": "Cardinal Sales Verification",
        "owner_suffix": "CARDINAL",
        "mop": "I"
    },

    "GENERAL": {
        "keywords": [],
        "sales_df": sales_df,
        "sales_column": "General Sales Verification",
        "owner_suffix": "",
        "mop": "D"
    }
}
# DETECT CUSTOMER
def detect_customer(remit_to="", full_text=""):
    combined_text = f"{remit_to} {full_text}".lower()
    for customer_name, config in CUSTOMER_CONFIG.items():
        for keyword in config["keywords"]:
            if keyword.lower() in combined_text:
                return customer_name
    return "GENERAL"

# OTB SALES LOAD LOOKUP FILE (FIXED)
otb_df = pd.read_excel(OTB_FILE, sheet_name=0)
otb_df.columns = otb_df.columns.str.strip()
otb_key_column = next(
    (
        column for column in otb_df.columns
        if "NDC" in re.sub(r"[^A-Z0-9]", "", str(column).upper())
        and "LOT" in re.sub(r"[^A-Z0-9]", "", str(column).upper())
    ),
    None
)
otb_qty_column = next(
    (
        column for column in otb_df.columns
        if re.sub(r"[^A-Z0-9]", "", str(column).upper()) in {"QTY", "QUANTITY"}
    ),
    None
)
otb_sold_to_column = next(
    (
        column for column in otb_df.columns
        if re.sub(r"[^A-Z0-9]", "", str(column).upper())
        == "SOLDTOPARTYDESC"
    ),
    None
)
if otb_key_column is None:
    raise ValueError(
        "OTB workbook is missing an NDC+LOT column. "
        f"Available columns: {list(otb_df.columns)}"
    )
if otb_qty_column is None:
    raise ValueError(
        "OTB workbook is missing a Qty/Quantity column. "
        f"Available columns: {list(otb_df.columns)}"
    )
otb_df.rename(
    columns={otb_key_column: "key", otb_qty_column: "Qty"},
    inplace=True
)
otb_df["key"] = otb_df["key"].astype(str).str.strip()
# # COLD STORAGE LOAD LOOKUP FILE (UPDATED)
# cold_df = pd.read_excel(COLD_STORAGE_FILE, sheet_name=0)
# cold_df.columns = cold_df.columns.str.strip()
# cold_df.rename(columns={                                            # Rename NDC column
#     "NDC Code": "NDC_MATCH"
# }, inplace=True)
def normalize_ndc(value):
    ndc = str(value).strip()
    if ndc.lower() in {"", "nan", "none"}:
        return ""
    ndc = re.sub(r"\.0$", "", ndc)
    return re.sub(r"\D", "", ndc)

def normalize_lookup_header(value):
    text = str(value).strip()
    if text.lower() in {"", "nan", "none"}:
        return ""
    text = re.sub(r"\.0$", "", text)
    return re.sub(r"[^A-Z0-9]", "", text.upper())

def normalize_lookup_text(value):
    text = str(value).strip()
    if text.lower() in {"", "nan", "none"}:
        return ""
    return re.sub(r"\s+", " ", text).casefold()

def normalize_product_words(value):
    generic_words = {
        "each", "tablet", "tablets", "capsule", "capsules", "caplet",
        "caplets", "injection", "solution", "suspension", "oral", "for",
        "with", "and", "the", "mg", "mcg", "ml", "unit", "units"
    }
    return {
        word for word in re.findall(r"[a-z]+", normalize_lookup_text(value))
        if len(word) >= 4 and word not in generic_words
    }

# cold_df["NDC_MATCH"] = cold_df["NDC_MATCH"].apply(normalize_ndc)
# cold_df = cold_df.drop_duplicates(subset=["NDC_MATCH"], keep="first")                           # OPTIONAL: remove duplicates (keep first match)
# DOSAGE LOOKUP (MULTI-COLUMN MAPPING)
dosage_df = pd.read_excel(DOSAGE_FILE)
dosage_df.columns = dosage_df.columns.str.strip()                       # Clean columns
dosage_df.rename(columns={"NDC Code": "NDC_MATCH"}, inplace=True)                   # Rename key column
dosage_df["NDC_MATCH"] = (
    dosage_df["NDC_MATCH"]
    .astype(str)
    .str.replace(r"\D", "", regex=True)
    .str.strip()
)
dosage_df = dosage_df.drop_duplicates(subset=["NDC_MATCH"], keep="first")                       # Remove duplicates
required_cols = [                                                       # Select required columns (range from NDC Code → Dimensions)
    "NDC_MATCH",
    "Material Description",
    "Sub Brand",
    "Size/dimenssions",
    "Dimensions"
]
required_cols = [col for col in required_cols if col in dosage_df.columns]                                      # Keep only existing columns (safe)
dosage_df = dosage_df[required_cols]
# COMMON HELPERS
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
    if re.search(r"\d{10,11}.*\$\d+\.\d+\s+\$\d+\.\d+", text, re.S):
        return "PHARMALINK"
    return "UNKNOWN"
def extract_customer_name(text):
    text = text.upper()
    if "CENCORA" in text:
        return "CENCORA"
    elif "MCKESSON" in text:
        return "MCKESSON"
    elif "CARDINAL" in text:
        return "CARDINAL"    
    return ""
# DETECT CUSTOMER
def detect_customer(remit_to):
    rt = str(remit_to).lower()
    for customer, config in CUSTOMER_CONFIG.items():
        for keyword in config["keywords"]:
            if keyword in rt:
                return customer
    return "GENERAL"
# PHARMALINK (UNCHANGED)
PL2_ROW_END = re.compile(r"\$\d*\.\d+\s+\$\d*\.\d+$")
PL2_ROW_PATTERN = re.compile(
    r"(?P<ndc>\d{10,11})\s+"
    r"(?P<body>.*?)\s+"
    r"\$(?P<unit>\d*\.\d+)\s+"
    r"\$(?P<extended>\d*\.\d+)$",
    re.S
)

_INMAR_ROW_PAT = re.compile(
    r"(?:(?P<prefix>[A-Z]{2})\s+)?"
    r"(?P<ndc>\d{10,11})\s+"
    r"(?P<desc>.*?)\s+"
    r"(?P<lot>[A-Z0-9]{3,})\s+"
    r"(?P<exp>\d{2}/\d{2}/\d{4})\s+"
    r"(?P<fpe>[A-Z])\s+"
    r"(?P<qty>\d+\.\d+)\s+"
    r"(?P<unit>\d+\.\d+)\s+"
    r"(?P<extended>\d*\.?\d+)$",
    re.S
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
                if not line:
                    continue
                if re.match(r"^\d{10,11}", line):
                    if buffer:
                        process_buffer(buffer, rows)
                    buffer = line
                else:
                    if buffer:
                        buffer += " " + line
                if buffer and PL2_ROW_END.search(buffer):
                    process_buffer(buffer, rows)
                    buffer = ""
    return rows

def process_buffer(buffer, rows):
    m = PL2_ROW_PATTERN.search(buffer)
    if not m:
        return
    body = m.group("body").strip()
    body = re.sub(r"\s+", " ", body)
    body = re.sub(r"-\s+", "-", body)
    parts = body.split()
    qty = lot = exp = ""
    while parts:
        token = parts[-1]
        if re.fullmatch(r"\d+", token):
            qty = parts.pop()
        elif re.fullmatch(r"\d{2}/\d{2}/\d{4}", token):
            exp = parts.pop()
        elif re.fullmatch(r"[A-Z0-9]{4,10}", token):
            lot = parts.pop()
        else:
            break
    description = " ".join(parts)
    rows.append({
        "NDC/UPC": m.group("ndc"),
        "DESCRIPTION": description,
        "LOT#": lot,
        "EXP.DATE": exp,
        "QTY": qty,
        "UNIT_PRICE": m.group("unit"),
        "EXTENDED_PRICE": m.group("extended")
    })
# INMAR PARSER (UNCHANGED)
_INMAR_ROW_END = re.compile(r"\d+\.\d+\s+\d+\.\d+\s*$")

_INMAR_ROW_PAT = re.compile(
    r"(?:(?P<prefix>[A-Z]{2})\s+)?"
    r"(?P<ndc>\d{10,11})\s+"
    r"(?P<body>.+?)\s+"
    r"(?P<unit>\d+\.\d+)\s+"
    r"(?P<extended>\d*\.?\d+)\s*$"
)
_INMAR_SKIP = re.compile(r"(DESCRIPTION|INVOICE|TOTAL|SUB-TOTAL|====|----)", re.I)

def _inmar_smart_split(body):
    parts = body.split()
    desc_parts = []
    lot = exp = fpe = qty = ""
    # STEP 1: EXP (DATE)
    for i, p in enumerate(parts):
        if re.fullmatch(r"\d{2}/\d{2}/\d{4}", p):
            exp = p.replace("-", "/")
            parts.pop(i)
            break
    # STEP 2: F/P/E
    for i, p in enumerate(parts):
        if p in ["F", "P", "E"]:
            fpe = p
            parts.pop(i)
            break
    # STEP 3: LOT (ALPHANUM WITH DIGIT)
    for i in range(len(parts)-1, -1, -1):
        if re.fullmatch(r"[A-Z0-9]{4,}", parts[i]) and any(c.isdigit() for c in parts[i]):
            lot = parts[i]
            parts.pop(i)
            break
    # STEP 4: QTY (FLOAT)  FIX
    for i in range(len(parts)-1, -1, -1):
        if re.fullmatch(r"\d+\.\d+", parts[i]):
            qty = parts[i]
            parts.pop(i)
            break
    # FINAL DESCRIPTION
    desc = " ".join(parts)
    return desc, lot, exp, fpe, qty, ""

def parse_inmar(pdf_path):
    rows = []
    buffer = ""
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue
            for line in text.split("\n"):
                line = line.strip()
                if not line:
                    continue             
                if re.match(r"^(?:[A-Z]{2}\s+)?\d{10,11}", line):                          # Detect new row (WITH MS/NC support)                 
                    if buffer:                                                                 # Process previous buffer BEFORE overwriting
                        _inmar_try_emit(buffer, rows)
                    buffer = line
                elif _INMAR_SKIP.search(line):
                    continue
                else:                  
                    if buffer:                                                                # Continue multi-line row
                        buffer += " " + line           
            if buffer:                                                                           # flush ONLY at page end
                _inmar_try_emit(buffer, rows)
                buffer = ""
    return rows

def format_ndc(ndc):
    ndc = re.sub(r"\D", "", str(ndc))
    if len(ndc) == 10:
        return f"{ndc[:5]}-{ndc[5:8]}-{ndc[8:]}"
    ndc = ndc.zfill(11)
    labeler = ndc[:5]
    product = ndc[6:9]   # shift by 1 to get 3-digit product
    package = ndc[9:]
    return f"{labeler}-{product}-{package}"

def _inmar_try_emit(buffer, rows):   
    buffer = re.sub(r"(?<=\s)\.(\d+)", r"0.\1", buffer)                                          # Fix .25 → 0.25    
    buffer = re.split(r"Piece Processing Fee|THIS DOCUMENT IS A RETURN", buffer)[0]                 #  REMOVE FOOTER NOISE
    m = _INMAR_ROW_PAT.search(buffer)
    if not m:
     print(" FORCED PARSE:", buffer)  
    try:
        parts = buffer.split()   
        ndc = next((p for p in parts if re.match(r"\d{10,11}", p)), "")                                          # Extract NDC       
        numbers = [p for p in parts if re.fullmatch(r"\d+\.\d+", p)]  
        
                                           # Extract numbers (unit & extended)
        unit = numbers[-2] if len(numbers) >= 2 else ""
        extended = numbers[-1] if len(numbers) >= 1 else ""      
        fpe = next((p for p in parts if p in ["F", "P", "E"]), "")                                # Extract F/P/E        
        prefix = ""                                                                                 # Extract PREFIX (GA, NC, etc.) 
        if re.fullmatch(r"[A-Z]{2}", parts[0]):
            prefix = parts[0]     
        # CORRECT QTY EXTRACTION (POSITION BASED)
        qty = ""
        partial = ""
        for i, p in enumerate(parts):
            if p in ["F", "P", "E"]:
                # next token after F/P/E is QTY
                if i + 1 < len(parts):
                    if re.fullmatch(r"\d+(\.\d+)?", parts[i + 1]):
                        qty = parts[i + 1]
                break
        if fpe == "P":
            partial = next(
                (p for p in parts if re.fullmatch(r"\d+%", p)),
                ""
            )
        # LOT EXTRACTION (FINAL FIX)
        lot = ""
        for i, p in enumerate(parts):            
            if re.fullmatch(r"\d{10,11}", p):                                           # Skip NDC (first numeric token)
                continue           
            if re.fullmatch(r"[A-Z0-9]{5,}", p) and any(c.isalpha() for c in p) and any(c.isdigit() for c in p):             # Match proper LOT pattern (like Z63W001, 1A3W001)
                lot = p
                break
        # Extract EXP
        exp_index = next(
            (
                i for i, p in enumerate(parts)
                if re.fullmatch(r"\d{2}[/-]\d{2}[/-]\d{4}", p)
            ),
            None
        )
        exp = parts[exp_index] if exp_index is not None else ""
        exp = exp.replace("-", "/") if exp else ""
        # DESCRIPTION EXTRACTION
        temp = re.sub(r"^[A-Z]{2}\s+", "", buffer)
        temp = re.sub(r"^\d{10,11}\s+", "", temp)
        temp = re.split(
            r"\s+[A-Z0-9]{5,}\s+\d{2}[/-]\d{2}[/-]\d{4}",
            temp
        )[0]
        desc_parts = temp.split()
        fpe_index = next(
            (
                i for i, token in enumerate(desc_parts)
                if token in {"F", "P", "E"}
            ),
            None
        )
        if fpe_index is not None:
            trailing_fields = desc_parts[:fpe_index]
            field_indices = []
            if exp_index is not None:
                field_indices.append(exp_index - (1 if prefix else 0) - 1)
            unknown_indices = [
                i for i, token in enumerate(trailing_fields)
                if token.casefold() == "unknown"
            ]
            if lot:
                lot_index = next(
                    (
                        i for i, token in enumerate(trailing_fields)
                        if token == lot
                    ),
                    None
                )
                if lot_index is not None:
                    field_indices.append(lot_index)
                unknown_after_lot = [
                    i for i in unknown_indices
                    if lot_index is not None and i > lot_index
                ]
                if unknown_after_lot and exp_index is None:
                    exp = trailing_fields[unknown_after_lot[-1]]
                    field_indices.append(unknown_after_lot[-1])
            elif unknown_indices:
                # A lone placeholder with no expiry date belongs to EXP.DATE;
                # otherwise placeholders fill LOT# then EXP.DATE.
                if exp_index is None and len(unknown_indices) == 1:
                    exp = trailing_fields[unknown_indices[0]]
                    field_indices.append(unknown_indices[0])
                else:
                    lot = trailing_fields[unknown_indices[0]]
                    field_indices.append(unknown_indices[0])
                if len(unknown_indices) > 1 and exp_index is None:
                    exp = trailing_fields[unknown_indices[-1]]
                    field_indices.append(unknown_indices[-1])
            if field_indices:
                desc_parts = desc_parts[:min(field_indices)]
            else:
                desc_parts = trailing_fields
        if exp_index is not None:
            # The expiry may appear after a lot token; only the description
            # before the first recognized trailing field belongs in this cell.
            exp_token_index = exp_index - (1 if prefix else 0) - 1
            if exp_token_index >= 0:
                desc_parts = desc_parts[:min(len(desc_parts), exp_token_index)]
        desc = " ".join(desc_parts).strip()
        rows.append({
           "State": prefix,
            "NDC/UPC": ndc if ndc else "",
            "DESCRIPTION": desc,
            "LOT#": lot,
            "EXP.DATE": exp,
            "F/P/E": fpe,
            "QTY": qty,   # FIXED (was missing)
            "PARTIAL": partial,
            "UNIT COST": unit,
            "EXTENDED COST": extended,
            "Quantity": "",
            "Concatenate": f"{format_ndc(ndc)}{lot}" if ndc else ""
        })
        return True
    except Exception as e:
        print("HARD FAIL:", buffer, e)
        return False
    
def calculate_sales_verification(df, source_df, qty_col_name):
    try:
        temp_df = source_df.copy()
        def normalize_key(val):
            return re.sub(r'[^A-Z0-9]', '', str(val).upper())
        temp_df["FINAL_KEY"] = (
            temp_df["key"]
            .astype(str)
            .str.strip()
            .apply(normalize_key)
        )     
        qty_col = None                                             # Detect qty column automatically
        for col in temp_df.columns:
            if "qty" in col.lower():
                qty_col = col
                break
        if not qty_col:
            print(f"No QTY column found for {qty_col_name}")
            df[qty_col_name] = ""
            return df
        temp_df[qty_col] = pd.to_numeric(temp_df[qty_col], errors="coerce").fillna(0)
        grouped = temp_df.groupby("FINAL_KEY", as_index=False)[qty_col].sum()
        data_map = dict(zip(grouped["FINAL_KEY"], grouped[qty_col]))      
        df[qty_col_name] = df["MATCH_KEY"].map(data_map).fillna(0)                                        # Apply mapping      
        df[qty_col_name] = df.groupby("Concatenate")[qty_col_name].transform(                             # Show only once per duplicate group
            lambda x: [x.iloc[0]] + [""] * (len(x) - 1)
        )
        return df
    except Exception as e:
        print(f"{qty_col_name} failed:", e)
        df[qty_col_name] = ""
        return df    
        def normalize_key(val):
            return re.sub(
                r'[^A-Z0-9]',
                '',
                str(val).upper()
            )

        temp["FINAL_KEY"] = (
            temp["key"]
            .astype(str)
            .str.strip()
            .apply(normalize_key)
        )

        qty_col = next(
            (
                col
                for col in temp.columns
                if "qty" in col.lower()
            ),
            None
        )

        if not qty_col:
            print(f"QTY column missing for {customer_name}")
            return df

        temp[qty_col] = pd.to_numeric(
            temp[qty_col],
            errors="coerce"
        ).fillna(0)

        grouped = (
            temp.groupby("FINAL_KEY", as_index=False)[qty_col]
            .sum()
        )

        sales_map = dict(
            zip(grouped["FINAL_KEY"], grouped[qty_col])
        )

        df[sales_column] = (
            df["MATCH_KEY"]
            .map(sales_map)
            .fillna(0)
        )

        # SHOW ONLY ONCE
        df[sales_column] = (
            df.groupby("Concatenate")[sales_column]
            .transform(
                lambda x: [x.iloc[0]] + [""] * (len(x) - 1)
            )
        )

        return df

    except Exception as e:

        print(f"{customer_name} validation failed:", e)

        return df
# DYNAMIC SUMMARY EXTRACTION
def extract_inmar_summary(pdf_path):
    summary_rows = []
    right_summary_rows = []
    summary_started = False
    captured_lines = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue
            lines = text.split("\n")
            for line in lines:
                clean_line = re.sub(
                    r"\s+",
                    " ",
                    line
                ).strip()
                # START SUMMARY
                if (
                    not summary_started
                    and (
                        "sub-total" in clean_line.lower()
                        or "processing fee" in clean_line.lower()
                        or "piece processing fee" in clean_line.lower()
                        or "total due" in clean_line.lower()
                    )
                ):
                    summary_started = True
                # SKIP UNTIL SUMMARY STARTS
                if not summary_started:
                    continue
                # VALID SUMMARY LINE
                if (
                    (
                        "Sub-Total" in clean_line
                        or "Total" in clean_line
                        or "Processing Fee" in clean_line
                        or "processing fee" in clean_line.lower()
                        or "Piece Processing Fee" in clean_line
                        or "piece processing fee" in clean_line.lower()
                    )
                    and
                    (
                        re.search(
                            r"\$(?:[\d,]+\.\d+|\.\d+)",
                            clean_line
                        )
                        or
                        re.search(
                            r"\s+\d+\s*$",
                            clean_line
                        )
                    )
                ):
                    captured_lines.append(clean_line)
                # STOP AFTER TOTAL DUE
                if "Total Due" in clean_line:
                    summary_started = False
                    break
    # BUILD SUMMARY ROWS
    for clean_line in captured_lines:
        amount = ""
        amount_match = re.search(
            r"\$((?:[\d,]+\.\d+)|(?:\.\d+))",
            clean_line
        )
        if amount_match:
            amount = amount_match.group(1)
        quantity = ""
        qty_match = re.search(
            r"(\d+)\s*$",
            clean_line
        )
        if qty_match:
            qty_value = qty_match.group(1)
            if not clean_line.endswith("." + qty_value):
                quantity = qty_value
        # CLEAN DESCRIPTION
        description = clean_line
        if amount_match:
            description = description.replace(
                amount_match.group(0),
                ""
            )
        if quantity and description.endswith(quantity):
            description = description[:-len(quantity)]
        description = re.sub(
            r"\s+",
            " ",
            description
        ).strip()
        # LEFT SUMMARY
        summary_rows.append({
            "DESCRIPTION": description,
            "EXTENDED COST": (
                amount
                if amount
                else quantity
            )
        })
        # RIGHT SUMMARY
        right_summary_rows.append({
            "DESCRIPTION": description,
            "Quantity": quantity
        })

    return summary_rows, right_summary_rows

def extract_header_details(pdf_path):
    remit_to = ""
    invoice_date = ""
    customer_name = ""
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages[:2]:
            text = page.extract_text()
            if not text:
                continue
            lines = text.split("\n")
            # MULTI-LINE REMIT TO BLOCK
            collecting = False
            remit_lines = []
            for line in lines:
                line_clean = line.strip()
                # START
                if re.search(r"Remit\s*To", line_clean, re.I):
                    collecting = True
                    line_clean = re.sub(
                        r"Remit\s*To[:\-]?",
                        "",
                        line_clean,
                        flags=re.I
                    ).strip()
                    if line_clean:
                        remit_lines.append(line_clean)
                    continue
                # STOP (SAFE)
                if collecting and re.search(r"(Page\s+\d+)", line_clean, re.I):
                    break
                # COLLECT
                if collecting:
                    remit_lines.append(line_clean)
            remit_to = " ".join(remit_lines).strip()
            # FALLBACK → SEARCH FULL TEXT IF KEYWORD MISSING
            rt_lower = remit_to.lower()
            full_text_lower = text.lower()
            if not any(x in rt_lower for x in ["mckesson", "cardinal", "cencora", "sam's club", "sams club", "sam club"]):
                if "mckesson" in full_text_lower or "@mckesson" in full_text_lower or "psas" in full_text_lower:
                    remit_to += " mckesson"
                elif "cardinal" in full_text_lower or "albertsons" in full_text_lower or "cvs" in full_text_lower:
                    remit_to += " cardinal"
                elif "cencora" in full_text_lower or "amerisource" in full_text_lower or "walgreens" in full_text_lower:
                    remit_to += " cencora"
                elif "sam's club" in full_text_lower or "sams club" in full_text_lower or "sam club" in full_text_lower:
                    remit_to += " sam's club"
            # CUSTOMER IDENTIFICATION (FINAL FIX)
            rt_lower = remit_to.lower()
            if any(x in rt_lower for x in ["mckesson", "@mckesson", "psas"]):
                customer_name = "MCKESSON"
            elif any(x in rt_lower for x in ["cardinal", "cvs", "albertsons"]):
                customer_name = "CARDINAL"
            elif any(x in rt_lower for x in [
                "cencora",
                "amerisource",
                "walgreens",
                "cgp"
            ]):
                customer_name = "CENCORA"
            
            else:
                customer_name = "UNKNOWN"
            # INVOICE DATE (KEEP SAME)
            date_match = re.search(
                r"(Invoice Date|Date)[:\-]?\s*(\d{2}[/-]\d{2}[/-]\d{4})",
                text,
                re.I
            )
            if date_match:
                invoice_date = date_match.group(2).replace("-", "/")
            if remit_to and invoice_date:
                break
    return remit_to, invoice_date, customer_name
# EXTRACT TOTALS (PHARMALINK)
def extract_totals(pdf_path):
    total_qty = ""
    total_amount = ""
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages[::-1]:  # read from last page
            text = page.extract_text()
            if not text:
                continue
            qty_match = re.search(r"Total\s+Qty\s+(\d+)", text, re.I)
            amt_match = re.search(r"Total\s+\$([\d,\.]+)", text, re.I)
            if qty_match:
                total_qty = qty_match.group(1)
            if amt_match:
                total_amount = amt_match.group(1)
            if total_qty or total_amount:
                break
    return total_qty, total_amount
# MAIN LOOP
for file in os.listdir(PDF_DIR):
    if file.startswith("~$"):
        continue
    if not file.lower().endswith(".pdf"):
        continue
    pdf_path = os.path.join(PDF_DIR, file)
    # PREFIX + GROUP EXTRACTION
    prefix_value = extract_prefix_from_filename(file)
    # Get full details (dict)
    prefix_details = get_group_from_prefix(prefix_value)   
    prefix_in_list = bool(prefix_details)
    print(f"Processing {file} with prefix '{prefix_value}' (found in list: {prefix_in_list})")
    # Extract individual values
    group_value = prefix_details["Group"]
    pricing_value = prefix_details["Pricing"]
    customer_type = prefix_details["Type of Customer"]    
    is_mha_gpo_cencora = str(prefix_value).strip().upper().startswith("MHA")
    if is_mha_gpo_cencora:
        pricing_value = "MHA GPO-CENCORA"
    standard_fallback_comment = (
        "Standard pricing approved as there was no contract pricing found"
        if prefix_in_list
        else "Standard pricing given"
    )
    excel_path = os.path.join(EXCEL_DIR, file.replace(".pdf", ".xlsx"))
    lines = extract_lines(pdf_path)
    vendor = detect_vendor(" ".join(lines[:50]))
    rows = []
    summary = {}
    summary_rows = []
    right_summary_rows = []
    customer_name = ""
    if vendor == "PHARMALINK":
        rows = parse_pharmalink_v2(pdf_path)
    elif vendor == "INMAR":
        rows = parse_inmar(pdf_path)
        pdf_name = os.path.splitext(file)[0]
        # remit_to, invoice_date = extract_header_details(pdf_path)
        remit_to, invoice_date, customer_name = extract_header_details(pdf_path)
        invoice_date_obj = pd.to_datetime(
            invoice_date,
            format="%m/%d/%Y",
            errors="coerce"
        )
        # FINAL CONTRACT PRICING DECISION ENGINE (NEW FIX)
        try:
            def normalize(val):
                return re.sub(r'[^A-Z0-9]', '', str(val).upper().strip())
            prefix_clean = str(prefix_value).strip().upper()
            group_clean = str(group_value).strip().upper()
            pricing_clean = str(pricing_value).strip().upper()
            customer_clean = str(customer_name).strip().upper()
            configured_owner_key, configured_mop = get_contract_owner_and_mop(
                pricing_value,
                group_value
            )
            mop_value = configured_mop
            is_indirect = mop_value == "I"
            owner_name = configured_owner_key or normalize(group_clean)
            owner_name = owner_name.strip().upper()
            print(f"Contract Mode: {'INDIRECT' if is_indirect else 'DIRECT'}")
            print(f"Owner Filter: {owner_name}")
            print(f"MOP: {mop_value}")
            # STEP 3: FILTER CONTRACT PRICING
            temp_lookup = lookup_df.copy()
            temp_lookup["Owner Name"] = temp_lookup["Owner Name"].astype(str).str.upper().str.strip()
            # SMART OWNER MATCH (FIXED)
            group_key = owner_name
            customer_key = customer_clean        # CARDINAL
            owner_names_clean = temp_lookup["Owner Name"].apply(normalize)
            if is_mha_gpo_cencora:
                owner_match = owner_names_clean.eq("MHAGPOCENCORA")
            elif is_indirect:
                if normalize(configured_owner_key) == "CENCORA":
                    owner_match = owner_names_clean.isin({
                        "CENCORAPHARMAGEN",
                        "PHARMACYSELECTCENCORA"
                    })
                else:
                    configured_owner_match = (
                        owner_names_clean.str.contains(
                            configured_owner_key,
                            na=False,
                            regex=False
                        )
                        if configured_owner_key
                        else pd.Series(False, index=temp_lookup.index)
                    )
                    normalized_group = normalize(group_clean)
                    normalized_customer = normalize(customer_key)
                    group_owner_match = (
                        owner_names_clean.str.contains(
                            normalized_group,
                            na=False,
                            regex=False
                        )
                        & owner_names_clean.str.contains(
                            normalized_customer,
                            na=False,
                            regex=False
                        )
                        if normalized_group and normalized_customer
                        else pd.Series(False, index=temp_lookup.index)
                    )
                    owner_match = configured_owner_match | group_owner_match
            elif configured_owner_key:
                owner_match = owner_names_clean.str.startswith(
                    configured_owner_key,
                    na=False
                )
            elif customer_clean == "CARDINAL":
                owner_match = owner_names_clean.str.contains(
                    r"CARDINAL(?:PRIMARY|BACKUP)",
                    na=False,
                    regex=True
                )
            else:
                owner_match = owner_names_clean.str.contains(
                    normalize(group_key),
                    na=False,
                    regex=False
                )
            filtered_lookup_df = temp_lookup[owner_match].copy()
            # STEP 4: APPLY MOP FILTER (CRITICAL)
            if "MOP" in temp_lookup.columns and configured_mop:
                filtered_lookup_df["MOP"] = filtered_lookup_df["MOP"].astype(str).str.upper().str.strip()
                filtered_lookup_df = filtered_lookup_df[
                    filtered_lookup_df["MOP"] == mop_value
                ]
            # STEP 5: DATE FILTER
            if not pd.isna(invoice_date_obj):
                filtered_lookup_df = filtered_lookup_df[
                (pd.to_datetime(filtered_lookup_df["Start Date"], errors="coerce") <= invoice_date_obj) &
                (pd.to_datetime(filtered_lookup_df["End Date"], errors="coerce") >= invoice_date_obj)
            ]
            # STEP 6: FALLBACK LOGIC
            if filtered_lookup_df.empty:
                print("No contract matched owner, MOP, and invoice date")
            # STEP 7: FINAL CLEANUP
            filtered_lookup_df["NDC_MATCH"] = (
                filtered_lookup_df["Product Ref Id"]
                .astype(str)
                .str.replace("-", "")
                .str.strip()
            )
            filtered_lookup_df = (
                filtered_lookup_df
                .sort_values(
                    by=["Price", "Start Date", "End Date"],
                    ascending=[True, False, False]
                )
                .drop_duplicates(subset=["NDC_MATCH"], keep="first")
            )
            print(f"Final Contract Rows: {len(filtered_lookup_df)}")
        except Exception as e:
            print("Contract pricing logic failed:", e)
        # CONTRACT PRICING FILTER (FINAL FIX)
        pricing_clean = str(pricing_value).strip().upper()
        print("pricing clean",pricing_clean)
         # CASE 1: WAC PRICING → FORCE DEFAULT WAC PRICE
        if pricing_clean in ["WAC PRICING", "WAC PRICE"]:
            print("WAC Pricing detected → forcing DEFAULT WAC PRICE")
            # CLEAN Owner Name FIRST (VERY IMPORTANT)
            lookup_df["Owner Name Clean"] = (
                lookup_df["Owner Name"]
                .astype(str)
                .str.upper()
                .str.replace(r'[^A-Z0-9]', '', regex=True)
                .str.strip()
            )
            # CLEAN TARGET VALUE
            target = "DEFAULTWACPRICE"
            # Step 1: Match using CLEANED value (NOT raw text)
            filtered_lookup_df = lookup_df[
                lookup_df["Owner Name Clean"].str.contains(target, na=False)
            ].copy()
            print("WAC rows before date filter:", len(filtered_lookup_df))
            # Step 2: Apply date filter safely
            if not pd.isna(invoice_date):
                filtered_lookup_df = filtered_lookup_df[
                    (pd.to_datetime(filtered_lookup_df["Start Date"], errors="coerce") <= invoice_date) &
                    (pd.to_datetime(filtered_lookup_df["End Date"], errors="coerce") >= invoice_date)
                ]
            print("WAC rows after date filter:", len(filtered_lookup_df))
            # Step 3: Fallback → latest available
            if filtered_lookup_df.empty:
                print("No valid DEFAULT WAC for date → using latest available")
                filtered_lookup_df = lookup_df[
                    lookup_df["Owner Name Clean"].str.contains(target, na=False)
                ].copy()
                filtered_lookup_df = filtered_lookup_df.sort_values(
                    by="End Date",
                    ascending=False
                )
            print("Final WAC rows:", len(filtered_lookup_df))
        # CASE 2: NON-WAC → NORMAL FLOW
        else:
            owner_names_clean = lookup_df["Owner Name"].astype(str).apply(
                lambda name: re.sub(r"[^A-Z0-9]", "", name.upper())
            )
            configured_owner_key, configured_mop = get_contract_owner_and_mop(
                pricing_value,
                group_value
            )
            required_mop = configured_mop
            if is_mha_gpo_cencora:
                owner_match = owner_names_clean.eq("MHAGPOCENCORA")
            elif required_mop == "I":
                if re.sub(r"[^A-Z0-9]", "", configured_owner_key.upper()) == "CENCORA":
                    owner_match = owner_names_clean.isin({
                        "CENCORAPHARMAGEN",
                        "PHARMACYSELECTCENCORA"
                    })
                else:
                    configured_owner_match = (
                        owner_names_clean.str.contains(
                            configured_owner_key,
                            na=False,
                            regex=False
                        )
                        if configured_owner_key
                        else pd.Series(False, index=lookup_df.index)
                    )
                    normalized_group = re.sub(
                        r"[^A-Z0-9]", "", str(group_value).upper()
                    )
                    normalized_customer = re.sub(
                        r"[^A-Z0-9]", "", str(customer_name).upper()
                    )
                    group_owner_match = (
                        owner_names_clean.str.contains(
                            normalized_group,
                            na=False,
                            regex=False
                        )
                        & owner_names_clean.str.contains(
                            normalized_customer,
                            na=False,
                            regex=False
                        )
                        if normalized_group and normalized_customer
                        else pd.Series(False, index=lookup_df.index)
                    )
                    owner_match = configured_owner_match | group_owner_match
            elif configured_owner_key:
                owner_match = owner_names_clean.str.contains(
                    rf"^{re.escape(configured_owner_key)}",
                    na=False,
                    regex=True
                )
            elif customer_name.strip().upper() == "CARDINAL":
                owner_match = owner_names_clean.str.contains(
                    r"CARDINAL(?:PRIMARY|BACKUP)",
                    na=False,
                    regex=True
                )
            else:
                group_name_clean = re.sub(r"[^A-Z0-9]", "", str(group_value).upper())
                owner_match = owner_names_clean.str.contains(
                    group_name_clean,
                    na=False,
                    regex=False
                )
            filtered_lookup_df = lookup_df[owner_match].copy()

            if "MOP" in filtered_lookup_df.columns and configured_mop:
                filtered_lookup_df["MOP"] = filtered_lookup_df["MOP"].astype(str).str.upper().str.strip()
                filtered_lookup_df = filtered_lookup_df[
                    filtered_lookup_df["MOP"] == required_mop
                ]

            if not pd.isna(invoice_date_obj) and not filtered_lookup_df.empty:
                date_matches = filtered_lookup_df[
                    (pd.to_datetime(filtered_lookup_df["Start Date"], errors="coerce") <= invoice_date_obj) &
                    (pd.to_datetime(filtered_lookup_df["End Date"], errors="coerce") >= invoice_date_obj)
                ]
                if date_matches.empty:
                    print("No contract active on invoice date")
                    filtered_lookup_df = filtered_lookup_df.iloc[0:0].copy()
                else:
                    filtered_lookup_df = date_matches
        # COMMON CLEANUP (VERY IMPORTANT)
        filtered_lookup_df["NDC_MATCH"] = (
            filtered_lookup_df["Product Ref Id"]
            .astype(str)
            .str.replace("-", "")
            .str.strip()
        )
        filtered_lookup_df = filtered_lookup_df.sort_values(
            by=["Price", "Start Date", "End Date"],
            ascending=[True, False, False]
        ).drop_duplicates(subset=["NDC_MATCH"], keep="first")
        # FIX LOG (IMPORTANT)
        if pricing_clean == "WAC PRICING" or pricing_clean == "WAC PRICE":
            print("Filtering Contract Pricing for Owner: DEFAULT WAC PRICE")
        else:
            print(f"Filtering Contract Pricing for Owner: {group_value}")
            print(f"Rows found: {len(filtered_lookup_df)}")
            print(f"Detected Prefix: {prefix_value} → Group: {group_value} → Pricing: {pricing_value} → Customer: {customer_type}")
        # DETERMINE SALES TYPE BASED ON REMIT TO
        sales_type = customer_name
        # FINAL SAFETY (NEVER UNKNOWN BREAK)
        if sales_type not in ["MCKESSON", "CENCORA", "CARDINAL"]:
            print(f"Unknown customer detected → Using GENERAL SALES")
            sales_type = "GENERAL"
        if remit_to:
            rt = remit_to.lower()
            if "mckesson" in rt:
                sales_type = "MCKESSON"
            elif "cencora" in rt or "walgreen" in rt:
                sales_type = "CENCORA"
   
    if not rows:
        print("No rows parsed")
        continue
    df = pd.DataFrame(rows)
    df["SAP NDC"] = df["NDC/UPC"].apply(
        lambda value: format_ndc(value)
        if re.fullmatch(r"\d{10,11}", str(value).strip())
        else ""
    )
    df["__order"] = range(len(df))
    df["NDC_MATCH"] = (
    df["NDC/UPC"]
    .astype(str)
    .str.replace("-", "", regex=False)
    .str.strip()
    )    
    df["Prefix"] = prefix_value
    df["Group"] = group_value
    df["Pricing"] = pricing_value
    df["Type of Customer"] = customer_type
    df["PDF_ROW_ID"] = range(len(df))                              
# FORCE TYPE COLUMN FIRST (NO DATA DAMAGE)
if "State" in df.columns:
    cols = list(df.columns)
    cols.remove("State")
    cols.insert(0, "State")
    df = df[cols]
# LOOKUP MERGE (FIXED - FORMAT SAFE)
pdf_ndc_set = set(df["NDC/UPC"].astype(str).str.strip())
lookup_ndc_set = set(lookup_df["Product Ref Id"].astype(str).str.strip())
common = pdf_ndc_set.intersection(lookup_ndc_set)
try:
    # SAFE MERGE (NO ROW DUPLICATION)
    df["NDC_MATCH"] = (
        df["SAP NDC"]
        .astype(str)
        .str.replace(r"\D", "", regex=True)
        .str.strip()
    )
    filtered_lookup_df["NDC_MATCH"] = (
        filtered_lookup_df["Product Ref Id"]
        .astype(str)
        .str.replace(r"\D", "", regex=True)
        .str.strip()
    )
    standard_df["NDC_MATCH"] = (
        standard_df["NDC"]
        .astype(str)
        .str.replace(r"\D", "", regex=True)
        .str.strip()
    )
    # lookup_df["NDC_MATCH"] = lookup_df["Product Ref Id"].astype(str).str.strip()
    standard_df["NDC_MATCH"] = (
    standard_df["NDC"]
    .astype(str)
    .str.replace(r"\D", "", regex=True)
    .str.strip()
    )
    standard_df = standard_df.drop_duplicates(subset=["NDC_MATCH"], keep="first")
    # REMOVE DUPLICATES
    filtered_lookup_df = filtered_lookup_df.sort_values(
        by=["Price", "Start Date", "End Date"],
        ascending=[True, False, False]
    ).drop_duplicates(subset=["NDC_MATCH"], keep="first")
    if "Price" not in filtered_lookup_df.columns:
         raise Exception("'Price' column not found in lookup file")
    def normalize_contract_owner(value):
        return re.sub(r"[^A-Z0-9]", "", str(value).upper())

    def resolve_contract_pricing_name(owner_name):
        owner_key = normalize_contract_owner(owner_name)
        for _, config in prefix_df.iterrows():
            pricing_name = str(config.get("Pricing", "")).strip()
            if not pricing_name or pricing_name.lower() in {"nan", "none"}:
                continue
            candidates = {
                normalize_contract_owner(config.get("Returning Customer", ""))
            }
            customer_type_value = str(
                config.get("Type of Customer", "")
            ).strip()
            indirect_match = re.search(
                r"indirect\s+through\s+(.+)",
                customer_type_value,
                re.IGNORECASE
            )
            group_name = str(config.get("Group", "")).strip()
            if indirect_match and group_name:
                candidates.add(
                    normalize_contract_owner(
                        f"{group_name} {indirect_match.group(1)}"
                    )
                )
            if owner_key and owner_key in candidates:
                return next(
                    (
                        line.strip()
                        for line in pricing_name.splitlines()
                        if line.strip()
                    ),
                    ""
                )
        return ""

    filtered_lookup_df["Contract Pricing Name"] = filtered_lookup_df[
        "Owner Name"
    ].apply(resolve_contract_pricing_name)
    # MERGE
    df = df.merge(
        filtered_lookup_df[["NDC_MATCH", "Price", "Contract Pricing Name"]],
        on="NDC_MATCH",
        how="left"
    )
    df = df.merge(
        standard_df[["NDC_MATCH", "Standard Price"]],
        on="NDC_MATCH",
        how="left"
    )
    # ADD THIS LINE (VERY IMPORTANT)
    df.rename(columns={"Price": "Contract Price"}, inplace=True)
    # FINAL PRICE LOGIC (FIXED)
    df["Contract Price"] = pd.to_numeric(
        df["Contract Price"], errors="coerce"
    ).map(round_money)
    df["Standard Price"] = pd.to_numeric(
        df["Standard Price"], errors="coerce"
    ).map(round_money)
    # FINAL PRICE (priority: Contract → Standard)
    df["Unit Price approved by Lifestar"] = df["Contract Price"].combine_first(df["Standard Price"]).map(round_money)
    # COMMENTS
    df["Customer Comments"] = ""
    default_contract_pricing_name = get_contract_pricing_comment(
        pricing_value,
        group_value
    )
    df.loc[
        df["Contract Price"].notna(),
        "Customer Comments"
    ] = default_contract_pricing_name
    df.drop(columns=["Contract Pricing Name"], inplace=True)
    df.loc[
        df["Contract Price"].isna() & df["Standard Price"].notna(),
        "Customer Comments"
    ] = standard_fallback_comment
    df.loc[
        df["Contract Price"].isna() & df["Standard Price"].isna(),
        "Customer Comments"
    ] = "Denied: No pricing found"
    # OVERRIDE → REPLACE "Denied: No pricing found" WITH STANDARD PRICE
    try:
        # Identify those rows
        mask_no_price = df["Customer Comments"] == "Denied: No pricing found"
        # CLEAN STANDARD PRICE (FIX ERROR)
        standard_df["Standard Price"] = (
            standard_df["Standard Price"]
            .astype(str)
            .str.strip()
            .replace({"nan": "", "None": ""})   # remove string nulls
        )
        # remove any non-numeric junk (₹, $, spaces, etc.)
        standard_df["Standard Price"] = standard_df["Standard Price"].str.replace(
            r"[^\d.]", "", regex=True
        )
        # convert safely
        standard_df["Standard Price"] = pd.to_numeric(
            standard_df["Standard Price"],
            errors="coerce"
        ).map(round_money)
        # Build mapping from standard_df (already available)
        std_price_map = (
            standard_df
            .dropna(subset=["Standard Price"])
            .set_index("NDC_MATCH")["Standard Price"]
            .to_dict()
        )
        # Fetch standard price again
        df.loc[mask_no_price, "Standard Price"] = df.loc[mask_no_price, "NDC_MATCH"].map(std_price_map)
        # Apply price where found
        df.loc[
            mask_no_price & df["Standard Price"].notna(),
            "Unit Price approved by Lifestar"
        ] = df.loc[
            mask_no_price & df["Standard Price"].notna(),
            "Standard Price"
        ]
        # Replace comment
        df.loc[
            mask_no_price & df["Standard Price"].notna(),
            "Customer Comments"
        ] = standard_fallback_comment
    except Exception as e:
        print("Standard fallback override failed:", e)
    # DOSAGE STRUCTURE FIX (NO EXTRA COLUMN)
    try:       
        df["NDC_MATCH"] = (
            df["SAP NDC"]
            .astype(str)
            .str.replace(r"\D", "", regex=True)
            .str.strip()
        )
        df = df.merge(                                                                       # Merge dosage data
            dosage_df,
            on="NDC_MATCH",
            how="left",
            validate="many_to_one"
        )
        #FINAL RULE: SHOW DOSAGE ONLY FOR "E"
        if "F/P/E" in df.columns:
            df["Dosage"] = df.apply(
                lambda row: row.get("Dimensions", "")
                if str(row["F/P/E"]).strip().upper() == "E"
                else "",
                axis=1
            )
        # REMOVE ORIGINAL COLUMNS (IMPORTANT)
        df.drop(columns=[
            "NDC_MATCH",
            "Size/dimenssions",
            "Dimensions",
            "Material Description",
            "Sub Brand"
        ], inplace=True, errors="ignore")
        # FINAL COLUMN ORDER (STRICT FORMAT)
        cols = list(df.columns)
        if "Dosage" in cols:
            cols.remove("Dosage")           
            if "EXTENDED COST" in cols:                                              # Insert AFTER EXTENDED COST
                idx = cols.index("EXTENDED COST")
                cols.insert(idx + 1, "Dosage")
            elif "EXTENDED_PRICE" in cols:
                idx = cols.index("EXTENDED_PRICE")
                cols.insert(idx + 1, "Dosage")
        df = df[cols]
    except Exception as e:
        print("Dosage structure failed:", e)
    # FINAL QUANTITY CALCULATION (AFTER DOSAGE MERGE)
    try:
        def calculate_quantity(row):
            try:
                qty_val = float(row["QTY"]) if row["QTY"] else 0
                fpe = str(row["F/P/E"]).strip().upper()
                # E → qty / dosage
                if fpe == "E":
                    dosage_val = float(row["Dosage"]) if row["Dosage"] else 0
                    return f"{round(qty_val / dosage_val, 4):.4f}" if dosage_val != 0 else ""
                # P → qty * partial %
                elif fpe == "P":
                    partial = row["PARTIAL"]
                    partial_val = float(partial.replace('%', '')) / 100 if partial else 1
                    return f"{round(qty_val * partial_val, 4):.4f}"
                # F → qty
                elif fpe == "F":
                    return f"{round(qty_val, 4):.4f}"
                return ""
            except:
                return ""
        df["Quantity"] = df.apply(calculate_quantity, axis=1)
    except Exception as e:
        print("Quantity calculation failed:", e)
    # CLEAN PRICES (VERY IMPORTANT)
    df["Contract Price"] = pd.to_numeric(df["Contract Price"], errors="coerce")
    df["Standard Price"] = pd.to_numeric(df["Standard Price"], errors="coerce")
    # CUSTOMER COMMENTS (FINAL FIX)
    # Initialize only if not exists
    if "Customer Comments" not in df.columns:
        df["Customer Comments"] = ""
    # Apply ONLY where standard is used
    df.loc[
        df["Contract Price"].isna() & df["Standard Price"].notna(),
        "Customer Comments"
    ] = standard_fallback_comment
    # MISSING LOT VALIDATION (NEW RULE)
    df["LOT#"] = df["LOT#"].astype(str).str.strip()
    df.loc[
        (df["LOT#"] == "") | (df["LOT#"].str.lower() == "nan"),
        "Customer Comments"
    ] = "Denied : Missing Lot information"
    df["Unit Price approved by Lifestar"] = df["Unit Price approved by Lifestar"].fillna(
    df["Standard Price"]
    )
    if "Quantity" in df.columns:                                 # Move column after Quantity
        cols = list(df.columns)
        cols.remove("Unit Price approved by Lifestar")
        qty_index = cols.index("Quantity")
        cols.insert(qty_index + 1, "Unit Price approved by Lifestar")
        df = df[cols]
    # AMOUNT APPROVED BY LIFESTAR (NEW COLUMN)
    try:        
        df["Unit Price approved by Lifestar_num"] = pd.to_numeric(                          # Convert to numeric safely
            df["Unit Price approved by Lifestar"], errors="coerce"
        )
        df["Quantity_num"] = pd.to_numeric(
            df["Quantity"], errors="coerce"
        )    
        df["Amount approved by Lifestar"] = df.apply(
            lambda row: multiply_money(
                row["Unit Price approved by Lifestar_num"],
                row["Quantity_num"]
            ),
            axis=1
        )
        df["Amount approved by Lifestar"] = df["Amount approved by Lifestar"].fillna("")                 # Replace NaN with blank     
        df.drop(columns=["Unit Price approved by Lifestar_num", "Quantity_num"], inplace=True)                 # Drop helper columns        
        cols = list(df.columns)                                                         # Move column after Unit Price approved by Lifestar
        cols.remove("Amount approved by Lifestar")
        price_index = cols.index("Unit Price approved by Lifestar")
        cols.insert(price_index + 1, "Amount approved by Lifestar")
        df = df[cols]        
        # DENIED COLUMN (FIXED PROPERLY)
        try:        
            df["UnitPrice_num"] = pd.to_numeric(                                # Convert values safely
                df["Unit Price approved by Lifestar"], errors="coerce"
            )
            df["ExtendedCost_num"] = pd.to_numeric(
                df.get("EXTENDED COST", df.get("EXTENDED_PRICE", "")),
                errors="coerce"
            )
            df["Denied"] = df.apply(
                lambda row: row["ExtendedCost_num"]
                if (pd.isna(row["UnitPrice_num"]) or row["UnitPrice_num"] == 0)
                else 0,
                axis=1
            )        
            df["Denied"] = df["Denied"].fillna("")                                                    # Clean output       
            df.drop(columns=["UnitPrice_num", "ExtendedCost_num"], inplace=True)                      # Drop helper columns          
            cols = list(df.columns)                                                                   # Move column after Amount approved by Lifestar
            cols.remove("Denied")
            amt_index = cols.index("Amount approved by Lifestar")
            cols.insert(amt_index + 1, "Denied")
            df = df[cols]            
            # PRICE VARIANCE COLUMN (NEW)
            try:              
                df["UnitPrice_num"] = pd.to_numeric(                                             # Convert required columns safely
                    df["Unit Price approved by Lifestar"], errors="coerce"
                )               
                df["UnitCost_num"] = customer_unit_costs(df)
                if "EXTENDED COST" in df.columns:                                                # Handle EXTENDED COST / PRICE
                    df["ExtendedCost_num"] = pd.to_numeric(df["EXTENDED COST"], errors="coerce")
                elif "EXTENDED_PRICE" in df.columns:
                    df["ExtendedCost_num"] = pd.to_numeric(df["EXTENDED_PRICE"], errors="coerce")
                else:
                    df["ExtendedCost_num"] = 0                
                df["AmountApproved_num"] = pd.to_numeric(                                        # Amount Approved
                    df["Amount approved by Lifestar"], errors="coerce"
                )              
                df["Denied_num"] = pd.to_numeric(df["Denied"], errors="coerce").fillna(0)        # Denied
                # MAIN FORMULA
                df["Price Variance"] = df.apply(
                    lambda row: 0
                    if row["UnitPrice_num"] == row["UnitCost_num"]
                    else (
                        (row["ExtendedCost_num"] - row["AmountApproved_num"])
                        if row["Denied_num"] == 0
                        else 0
                    ),
                    axis=1
                )             
                df["Price Variance"] = df["Price Variance"].fillna("")         # Clean output              
                # Explain negative variance when approved pricing exceeds customer cost.
                if "Customer Comments" not in df.columns:
                    df["Customer Comments"] = ""
                customer_cost = df["UnitCost_num"]
                negative_variance = pd.to_numeric(
                    df["Price Variance"], errors="coerce"
                ) < 0
                not_denied = ~df["Customer Comments"].astype(str).str.contains(
                    "Denied", case=False, na=False
                )
                contract_higher = (
                    negative_variance
                    & not_denied
                    & df["Contract Price"].notna()
                    & (df["Contract Price"] > customer_cost)
                )
                df.loc[
                    contract_higher,
                    "Customer Comments"
                ] = "Customer Pricing approved as Contract Pricing was Higher"
                apply_customer_price = (
                    negative_variance
                    & not_denied
                    & customer_cost.notna()
                )
                df.loc[
                    apply_customer_price,
                    "Unit Price approved by Lifestar"
                ] = customer_cost[apply_customer_price].map(round_money)
                quantity_for_reprice = pd.to_numeric(
                    df["Quantity"], errors="coerce"
                )

                df.loc[
                    apply_customer_price,
                    "Amount approved by Lifestar"
                ] = pd.Series(
                    [
                        multiply_money(price, quantity)
                        for price, quantity in zip(
                            customer_cost.loc[apply_customer_price],
                            quantity_for_reprice.loc[apply_customer_price]
                        )
                    ],
                    index=df.index[apply_customer_price]
                )

                df.loc[apply_customer_price, "Price Variance"] = 0.0
                df.drop(columns=[                                             # Drop helper columns
                    "UnitPrice_num",
                    "UnitCost_num",
                    "ExtendedCost_num",
                    "AmountApproved_num",
                    "Denied_num"
                ], inplace=True)
                cols = list(df.columns)                                                        # Move column after Denied
                cols.remove("Price Variance")
                denied_index = cols.index("Denied")
                cols.insert(denied_index + 1, "Price Variance")
                df = df[cols]                              
                # ADD EMPTY COLUMN (AFTER PRICE VARIANCE)
                try:
                    if "Customer Comments" not in df.columns:
                        df["Customer Comments"] = ""                        
                    cols = list(df.columns)                                                  # Reorder columns
                    if "Price Variance" in cols:                                             # cols.remove(new_col_name)
                        idx = cols.index("Price Variance")
                    df = df[cols]
                except Exception as e:
                    print("Failed to add empty column:", e)
                # LIFESTAR VS CUSTOMER (NEW COLUMN)
                try:                   
                    df["UnitPrice_num"] = pd.to_numeric(                                       # Convert Unit Price approved by Lifestar
                        df["Unit Price approved by Lifestar"], errors="coerce"  
                    )                 
                    df["UnitCost_num"] = customer_unit_costs(df)
                    # Formula: Lifestar vs Customer = Unit Price approved - Unit Cost
                    df["Lifestar vs Customer"] = (
                        df["UnitPrice_num"] - df["UnitCost_num"]
                    )
                    # Clean output
                    df["Lifestar vs Customer"] = df["Lifestar vs Customer"].fillna("")
                    # Drop helper columns
                    df.drop(columns=["UnitPrice_num", "UnitCost_num"], inplace=True)
                    # Move column after Price Variance
                    cols = list(df.columns)
                    # Remove columns to reinsert in correct order
                    for col in ["Customer Comments", "Lifestar vs Customer"]:
                        if col in cols:
                            cols.remove(col)
                    # Insert in correct sequence
                    if "Price Variance" in cols:
                        idx = cols.index("Price Variance")
                        cols.insert(idx + 1, "Customer Comments")
                        cols.insert(idx + 2, "Lifestar vs Customer")
                    df = df[cols]                  
                    # TOTAL APPROVED VS CLAIMED (NEW COLUMN)
                    try:
                        # Convert Amount Approved
                        df["AmountApproved_num"] = pd.to_numeric(
                            df["Amount approved by Lifestar"], errors="coerce"
                        )
                        # Handle EXTENDED COST (INMAR) / EXTENDED PRICE (PHARMALINK)
                        if "EXTENDED COST" in df.columns:
                            df["ExtendedCost_num"] = pd.to_numeric(df["EXTENDED COST"], errors="coerce")
                        elif "EXTENDED_PRICE" in df.columns:
                            df["ExtendedCost_num"] = pd.to_numeric(df["EXTENDED_PRICE"], errors="coerce")
                        else:
                            df["ExtendedCost_num"] = 0
                        # Formula:
                        # Total Approved vs Claimed = Amount Approved - Extended Cost
                        df["Total Approved vs Claimed"] = (
                            df["AmountApproved_num"] - df["ExtendedCost_num"]
                        )
                        # Clean output
                        df["Total Approved vs Claimed"] = df["Total Approved vs Claimed"].fillna("")
                        # Drop helper columns
                        df.drop(columns=["AmountApproved_num", "ExtendedCost_num"], inplace=True)
                        # Move column after Lifestar vs Customer
                        cols = list(df.columns)
                        cols.remove("Total Approved vs Claimed")
                        lvc_index = cols.index("Lifestar vs Customer")
                        cols.insert(lvc_index + 1, "Total Approved vs Claimed")
                        df = df[cols]
                    except Exception as e:
                        print("Total Approved vs Claimed calculation failed:", e)
                except Exception as e:
                    print("Lifestar vs Customer calculation failed:", e)
            except Exception as e:
                print("Price Variance calculation failed:", e)
        except Exception as e:
            print("Denied calculation failed:", e)    
    except Exception as e:
        print("Amount calculation failed:", e)
except Exception as e:
    print("Lookup merge failed:", e)
# SAP EXPIRY DATE (SALES VLOOKUP REPLACEMENT)
try:
    sales_df.rename(columns={
        sales_df.columns[3]: "key",   # Column D
        sales_df.columns[5]: "SAP Expiry Date"  # Column F
    }, inplace=True)
    # Clean key
    sales_df["key"] = sales_df["key"].astype(str).str.strip()
    # Ensure Concatenate exists
    if "Concatenate" in df.columns:
        df["Concatenate"] = df["Concatenate"].astype(str).str.strip()
        sales_expiry_lookup = sales_df[["key", "SAP Expiry Date"]].copy()
        sales_expiry_lookup["NDC_LOT_KEY"] = sales_expiry_lookup["key"].map(
            normalize_lookup_header
        )
        sales_expiry_lookup = sales_expiry_lookup.loc[
            sales_expiry_lookup["NDC_LOT_KEY"].ne("")
        ].drop_duplicates(subset=["NDC_LOT_KEY"], keep="first")
        sales_expiry_map = sales_expiry_lookup.set_index("NDC_LOT_KEY")[
            "SAP Expiry Date"
        ].to_dict()
        sales_match_keys = df["Concatenate"].map(normalize_lookup_header)
        sales_data_lot_match = sales_match_keys.isin(sales_expiry_map)
        df["SAP Expiry Date"] = sales_match_keys.map(sales_expiry_map)
        df["SAP Expiry Date"] = pd.to_datetime(
            df["SAP Expiry Date"], errors="coerce"
        ).dt.strftime("%m/%d/%Y").fillna("")
        # DATE CHECK (SAP vs PDF EXPIRY)
        try:
            # Convert both columns to datetime
            df["SAP_Date"] = pd.to_datetime(df["SAP Expiry Date"], errors="coerce")
            df["PDF_Date"] = pd.to_datetime(df["EXP.DATE"], errors="coerce")
            # Use the SAP lookup expiry in the PDF expiry field when both
            # dates exist but disagree; retain the original SAP lookup value.
            expiry_mismatch = (
                df["SAP_Date"].notna()
                & df["PDF_Date"].notna()
                & df["SAP_Date"].ne(df["PDF_Date"])
            )
            df.loc[expiry_mismatch, "EXP.DATE"] = (
                df.loc[expiry_mismatch, "SAP_Date"]
                .dt.strftime("%m/%d/%Y")
            )
            df.loc[expiry_mismatch, "PDF_Date"] = df.loc[
                expiry_mismatch, "SAP_Date"
            ]
            # Compare dates after reconciling mismatches.
            df["Date Check"] = df["SAP_Date"] == df["PDF_Date"]
            # DATE CHECK VALIDATION → CUSTOMER COMMENTS
            try:
                # Normalize Date Check values (handle TRUE/FALSE/string)
                df["Date Check"] = df["Date Check"].astype(str).str.upper()

                invalid_expiry_mask = (
                    df["Date Check"].eq("FALSE") & ~sales_data_lot_match
                )
                df.loc[
                    invalid_expiry_mask,
                    "Customer Comments"
                ] = "Denied : Invalid Lot"
            except Exception as e:
                print("Date Check Customer Comment failed:", e)
            # Replace NaT comparisons with blank (optional)
            df["Date Check"] = df["Date Check"].fillna("")
            # Drop helper columns
            df.drop(columns=["SAP_Date", "PDF_Date"], inplace=True)
            # Move column after SAP Expiry Date
            cols = list(df.columns)
            cols.remove("Date Check")
            if "SAP Expiry Date" in cols:
                idx = cols.index("SAP Expiry Date")
                cols.insert(idx + 1, "Date Check")
            df = df[cols]
            # FINAL FIX → MISSING LOT & INVALID LOT (MATCHES MANUAL)
            try:
                # Ensure column exists
                if "Customer Comments" not in df.columns:
                    df["Customer Comments"] = ""
                df["Customer Comments"] = df["Customer Comments"].fillna("").astype(str)
                # Normalize columns (VERY IMPORTANT)
                lot_col = df["LOT#"].astype(str).str.strip().str.upper()
                sap_exp_col = df["SAP Expiry Date"].astype(str).str.strip().str.upper()
                date_check_col = df["Date Check"].astype(str).str.strip().str.upper()
                # Standardize NA values
                sap_exp_col = sap_exp_col.replace(["NAN", "NAT", ""], "#N/A")
                date_check_col = date_check_col.replace(["NAN", "NAT", ""], "#N/A")
                # Base condition → BOTH must be #N/A
                base_condition = (
                    (sap_exp_col == "#N/A") &
                    (date_check_col == "#N/A") &
                    (~sales_data_lot_match)
                )
                # Missing Lot condition
                lot_missing = (
                    (lot_col == "") |
                    (lot_col == "UNKNOWN") |
                    (lot_col == "NAN")
                )
                # Do NOT override existing DENIED comments
                already_denied = df["Customer Comments"].str.contains("Denied", case=False, na=False)
                # CASE 1 → Missing Lot
                df.loc[
                    lot_missing, # & (~already_denied),
                    "Customer Comments"
                ] = "Denied : Missing Lot information"
                # CASE 2 → Invalid Lot
                df.loc[
                    base_condition & (~lot_missing), # & (~already_denied),
                    "Customer Comments"
                ] = "Denied : Invalid Lot"
                invalid_lot_mask = (
                    df["Customer Comments"].eq("Denied : Invalid Lot")
                    & ~sales_data_lot_match
                )
                sap_ndc_before_update = df["SAP NDC"].map(normalize_ndc)
                book2_product_match_indices = set()
                batch_column = next(
                    (
                        column for column in sales_df_batch_lookup.columns
                        if normalize_lookup_header(column) == "BATCH"
                    ),
                    None
                )
                sales_ndc_column = next(
                    (
                        column for column in sales_df_batch_lookup.columns
                        if "NDC" in normalize_lookup_header(column)
                        and "LOT" not in normalize_lookup_header(column)
                    ),
                    None
                )
                sap_product_column = next(
                    (
                        column for column in book2_df.columns
                        if normalize_lookup_header(column) == "SAPPRODUCTNAME"
                    ),
                    None
                )
                if batch_column and sales_ndc_column:
                    sales_batch_keys = sales_df_batch_lookup[batch_column].map(
                        normalize_lookup_header
                    )
                    for row_index in df.index[invalid_lot_mask]:
                        batch_key = normalize_lookup_header(df.at[row_index, "LOT#"])
                        if not batch_key:
                            continue
                        sales_matches = sales_df_batch_lookup.loc[
                            sales_batch_keys == batch_key
                        ]
                        sales_ndcs = {
                            normalize_ndc(value)
                            for value in sales_matches[sales_ndc_column]
                            if len(normalize_ndc(value)) in {10, 11}
                        }
                        if not sales_ndcs:
                            continue
                        if len(book2_df.columns) <= 2 or sap_product_column is None:
                            print(
                                f"Book2 Item column C or SAP Product Name unavailable "
                                f"for LOT# {df.at[row_index, 'LOT#']}"
                            )
                            if len(sales_ndcs) == 1:
                                df.at[row_index, "SAP NDC"] = format_ndc(next(iter(sales_ndcs)))
                            continue
                        book2_ndcs = book2_df.iloc[:, 2].map(normalize_ndc)
                        description_words = normalize_product_words(
                            df.at[row_index, "DESCRIPTION"]
                        )
                        book2_description_match = book2_df[sap_product_column].map(
                            lambda product_name: bool(
                                description_words.intersection(
                                    normalize_product_words(product_name)
                                )
                            )
                        )
                        ndc_match = book2_ndcs.isin(sales_ndcs)
                        matching_ndcs = set(
                            book2_ndcs[ndc_match & book2_description_match]
                        ) - {""}
                        if not matching_ndcs:
                            matching_ndcs = set(
                                book2_ndcs[book2_description_match]
                            ) - {""}
                        matching_ndcs = {
                            ndc for ndc in matching_ndcs
                            if len(ndc) in {10, 11}
                        }
                        if len(matching_ndcs) == 1:
                            book2_product_match_indices.add(row_index)
                            df.at[row_index, "SAP NDC"] = format_ndc(
                                next(iter(matching_ndcs))
                            )
                            print(
                                f"Invalid-lot Book2 NDC match: LOT# {df.at[row_index, 'LOT#']}; "
                                f"SAP NDC set to {df.at[row_index, 'SAP NDC']}"
                            )
                        elif not matching_ndcs and len(sales_ndcs) == 1:
                            df.at[row_index, "SAP NDC"] = format_ndc(next(iter(sales_ndcs)))
                            print(
                                f"Book2 NDC not found for LOT# {df.at[row_index, 'LOT#']}; "
                                f"using unique Sales Data NDC {df.at[row_index, 'SAP NDC']}"
                            )
                        else:
                            print(
                                f"AMBIGUOUS: LOT# {df.at[row_index, 'LOT#']}; "
                                f"multiple Book2 or Sales Data NDC matches; SAP NDC unchanged"
                            )
                updated_ndc_mask = df["SAP NDC"].map(normalize_ndc).ne(
                    sap_ndc_before_update
                )
                updated_ndc_indices = df.index[
                    updated_ndc_mask
                    | df.index.isin(book2_product_match_indices)
                ]
                if len(updated_ndc_indices):
                    df.loc[updated_ndc_indices, "Concatenate"] = (
                        df.loc[updated_ndc_indices, "SAP NDC"].astype(str)
                        + df.loc[updated_ndc_indices, "LOT#"].astype(str)
                    )
                    updated_keys = (
                        df.loc[updated_ndc_indices, "Concatenate"]
                        .map(normalize_lookup_header)
                    )
                    updated_expiry = pd.to_datetime(
                        updated_keys.map(sales_expiry_map), errors="coerce"
                    ).dt.strftime("%m/%d/%Y")
                    df.loc[updated_ndc_indices, "SAP Expiry Date"] = (
                        updated_expiry.fillna("")
                    )
                    sap_dates = pd.to_datetime(
                        df.loc[updated_ndc_indices, "SAP Expiry Date"],
                        errors="coerce"
                    )
                    pdf_dates = pd.to_datetime(
                        df.loc[updated_ndc_indices, "EXP.DATE"],
                        errors="coerce"
                    )
                    expiry_mismatch = (
                        sap_dates.notna()
                        & pdf_dates.notna()
                        & sap_dates.ne(pdf_dates)
                    )
                    mismatch_indices = expiry_mismatch.index[expiry_mismatch]
                    df.loc[mismatch_indices, "EXP.DATE"] = (
                        sap_dates.loc[mismatch_indices]
                        .dt.strftime("%m/%d/%Y")
                    )
                    pdf_dates.loc[mismatch_indices] = sap_dates.loc[
                        mismatch_indices
                    ]
                    df.loc[updated_ndc_indices, "Date Check"] = (
                        sap_dates.eq(pdf_dates).astype(str).str.upper()
                    )
                    updated_sales_data_lot_match = updated_keys.isin(
                        sales_expiry_map
                    )

                    updated_ndcs = df.loc[updated_ndc_indices, "SAP NDC"].map(
                        normalize_ndc
                    )
                    dosage_map = (
                        dosage_df.drop_duplicates(
                            subset=["NDC_MATCH"], keep="first"
                        )
                        .set_index("NDC_MATCH")["Dimensions"]
                        .to_dict()
                    )
                    updated_dosages = updated_ndcs.map(dosage_map)
                    is_each_row = (
                        df.loc[updated_ndc_indices, "F/P/E"]
                        .astype(str)
                        .str.strip()
                        .str.upper()
                        .eq("E")
                    )
                    df.loc[updated_ndc_indices, "Dosage"] = (
                        updated_dosages.where(is_each_row, "").fillna("")
                    )
                    df.loc[updated_ndc_indices, "Quantity"] = df.loc[
                        updated_ndc_indices
                    ].apply(calculate_quantity, axis=1)
                    contract_price_map = (
                        filtered_lookup_df.drop_duplicates(
                            subset=["NDC_MATCH"], keep="first"
                        ).set_index("NDC_MATCH")["Price"].to_dict()
                    )
                    standard_price_map = (
                        standard_df.drop_duplicates(
                            subset=["NDC_MATCH"], keep="first"
                        ).set_index("NDC_MATCH")["Standard Price"].to_dict()
                    )
                    contract_prices = pd.to_numeric(
                        updated_ndcs.map(contract_price_map), errors="coerce"
                    )
                    standard_prices = pd.to_numeric(
                        updated_ndcs.map(standard_price_map), errors="coerce"
                    )
                    approved_prices = contract_prices.combine_first(standard_prices)
                    df.loc[updated_ndc_indices, "Contract Price"] = contract_prices
                    df.loc[updated_ndc_indices, "Standard Price"] = standard_prices
                    df.loc[
                        updated_ndc_indices,
                        "Unit Price approved by Lifestar"
                    ] = approved_prices

                    default_pricing_name = get_contract_pricing_comment(
                        pricing_value,
                        group_value
                    )
                    recalculated_comments = pd.Series(
                        default_pricing_name,
                        index=updated_ndcs.index
                    )
                    recalculated_comments.loc[contract_prices.isna() & standard_prices.notna()] = (
                        standard_fallback_comment
                    )
                    recalculated_comments.loc[contract_prices.isna() & standard_prices.isna()] = (
                        "Denied: No pricing found"
                    )
                    book2_product_matched = pd.Series(
                        updated_ndc_indices.isin(book2_product_match_indices),
                        index=updated_ndc_indices
                    )
                    invalid_lot_after_update = (
                        df.loc[updated_ndc_indices, "Date Check"].eq("FALSE")
                        & ~book2_product_matched
                        & ~updated_sales_data_lot_match
                    )
                    recalculated_comments.loc[invalid_lot_after_update] = (
                        "Denied : Invalid Lot"
                    )
                    recalculated_comments.loc[
                        df.loc[updated_ndc_indices, "LOT#"]
                        .astype(str).str.strip().str.upper().isin(["", "NAN", "UNKNOWN"])
                    ] = "Denied : Missing Lot information"
                    df.loc[updated_ndc_indices, "Customer Comments"] = (
                        recalculated_comments
                    )

                    quantities = pd.to_numeric(
                        df.loc[updated_ndc_indices, "Quantity"], errors="coerce"
                    )
                    claimed_column = (
                        "EXTENDED COST"
                        if "EXTENDED COST" in df.columns
                        else "EXTENDED_PRICE"
                    )
                    claimed_amounts = pd.to_numeric(
                        df.loc[updated_ndc_indices, claimed_column]
                        .astype(str).str.replace(r"[$,]", "", regex=True),
                        errors="coerce"
                    )
                    approved_amounts = pd.Series(
                        [
                            multiply_money(price, quantity)
                            for price, quantity in zip(
                                approved_prices, quantities
                            )
                        ],
                        index=updated_ndc_indices
                    )
                    df.loc[updated_ndc_indices, "Amount approved by Lifestar"] = (
                        approved_amounts.fillna("")
                    )
                    denied_amounts = claimed_amounts.where(
                        approved_prices.isna() | approved_prices.eq(0), 0
                    )
                    df.loc[updated_ndc_indices, "Denied"] = denied_amounts.fillna("")
                    customer_costs = customer_unit_costs(df).loc[
                        updated_ndc_indices
                    ]
                    price_variances = (claimed_amounts - approved_amounts).where(
                        approved_prices.ne(customer_costs), 0
                    ).where(denied_amounts.eq(0), 0)
                    df.loc[updated_ndc_indices, "Price Variance"] = (
                        price_variances.fillna("")
                    )
                    df.loc[updated_ndc_indices, "Lifestar vs Customer"] = (
                        approved_prices - customer_costs
                    ).fillna("")
                    df.loc[updated_ndc_indices, "Total Approved vs Claimed"] = (
                        approved_amounts - claimed_amounts
                    ).fillna("")
            except Exception as e:
                print("Final Missing/Invalid Lot logic failed:", e)            
        except Exception as e:
           print("Date Check failed:", e)                        
        # 6 MONTH & 12 MONTH EXPIRY CHECK (FINAL CORRECT LOGIC)
        try:
            inv_date_obj = parse_date_value(invoice_date)
            def calculate_expiry(row):
                if pd.isna(inv_date_obj):
                    return pd.Series([None, None])

                sap_exp_date = parse_date_value(row.get("SAP Expiry Date"))
                six_value = (
                    (
                        inv_date_obj + timedelta(days=180) - sap_exp_date
                    ).days
                    if not pd.isna(sap_exp_date)
                    else None
                )

                twelve_value = (
                    -(
                        sap_exp_date - (inv_date_obj - timedelta(days=365))
                    ).days
                    if not pd.isna(sap_exp_date)
                    else None
                )
                return pd.Series([six_value, twelve_value])
            df[[
                "6 Months Expiry Check (this should be positive)",
                "12 months Expiry Check (this should be negative)"
            ]] = df.apply(calculate_expiry, axis=1)
        except Exception as e:
            print("Expiry calculation failed:", e)
    # APPLY EXPIRY-BASED DENIED COMMENTS (NO CHANGE TO EXISTING)
    try:
        # Ensure column exists
        if "Customer Comments" not in df.columns:
            df["Customer Comments"] = ""
        df["Customer Comments"] = df["Customer Comments"].fillna("").astype(str)
        six_col = "6 Months Expiry Check (this should be positive)"
        twelve_col = "12 months Expiry Check (this should be negative)"
        # Convert safely (in case of mixed types)
        df[six_col] = pd.to_numeric(df[six_col], errors="coerce")
        df[twelve_col] = pd.to_numeric(df[twelve_col], errors="coerce")
        # Conditions
        mask_6_negative = df[six_col] < 0
        mask_12_positive = df[twelve_col] > 0
        # Do NOT overwrite already denied comments
        already_denied = df["Customer Comments"].str.contains("Denied", case=False, na=False)
        # Apply 6 month rule
        df.loc[
            mask_6_negative & (~already_denied),
            "Customer Comments"
        ] = "Denied : Outside of Return Policy - more than 6 months to expiry date"        
        # Apply 12 month rule
        df.loc[
            mask_12_positive & (~already_denied),
            "Customer Comments"
        ] = "Denied - Outside of Return Policy - more than 12 month expired date"
    except Exception as e:
        print("Expiry comment logic failed:", e)    
    # GENERAL SALES VERIFICATION (CORRECT GROUPING FROM SALES)
    try:
        # TRUE SALES GROUPING (NO LOSS)
        sales_df_gsv = sales_df.copy()
        # normalize
        def normalize_key(val):
            return re.sub(r'[^A-Z0-9]', '', str(val).upper())
        sales_df_gsv["FINAL_KEY"] = (
            sales_df_gsv["key"]
            .astype(str)
            .str.strip()
            .apply(normalize_key)
        )
        # Clean qty
        sales_df_gsv["QTY"] = pd.to_numeric(
            sales_df_gsv["QTY"], errors="coerce"
        ).fillna(0)
        # ACTUAL GROUPING
        sales_grouped = (
            sales_df_gsv.groupby("FINAL_KEY", as_index=False)["QTY"]
            .sum()
        )
        # Convert to dictionary
        sales_map = dict(zip(sales_grouped["FINAL_KEY"], sales_grouped["QTY"]))
        # BUILD PDF KEY (NDC + LOT)
        df["NDC/UPC"] = df["NDC/UPC"].astype(str).str.strip()
        df["LOT#"] = df["LOT#"].astype(str).str.strip()
        df["Concatenate"] = df["SAP NDC"] + df["LOT#"]
        df["Concatenate"] = (
            df["Concatenate"]
            .astype(str)
            .str.replace(r'\s+', '', regex=True)
            .str.replace('\xa0', '', regex=False)
            .str.strip()
            # .apply(normalize_key)
        )
        df["MATCH_KEY"] = (
            df["Concatenate"]
            .astype(str)
            .apply(lambda x: re.sub(r'[^A-Z0-9]', '', x.upper()))
        )
        # MAP GROUPED SALES QTY → PDF
        df["General Sales Verification"] = (
            df["MATCH_KEY"].map(sales_map).fillna(0)
        )
        # FIX DISPLAY (SHOW ONLY ONCE PER GROUP)
        df["General Sales Verification"] = df.groupby("Concatenate")[
            "General Sales Verification"
        ].transform(lambda x: [x.iloc[0]] + [""] * (len(x) - 1))
        # POSITION COLUMN
        cols = list(df.columns)
        cols.remove("General Sales Verification")
        if "Date Check" in cols:
            idx = cols.index("Date Check")
            cols.insert(idx + 1, "General Sales Verification")
        df = df[cols]        
        # CUSTOMER SPECIFIC SALES VERIFICATION
        try:
            detected_customer = sales_type.upper().strip()
            print(f"Detected Customer : {detected_customer}")
            customer_map = {
                "MCKESSON": (
                    mck_df,
                    "Mckesson Sales Verification"
                ),
                "CENCORA": (
                    cencora_df,
                    "Cencora Sales Verification"
                ),
                "CARDINAL": (
                    cardinal_df,
                    "Cardinal Sales Verification"
                )
            }
            if detected_customer in customer_map:
                source_df, column_name = customer_map[detected_customer]
                if source_df is not None and not source_df.empty:
                    temp_df = source_df.copy()
                    def normalize_key(val):
                        return re.sub(
                            r'[^A-Z0-9]',
                            '',
                            str(val).upper()
                        )

                    temp_df["FINAL_KEY"] = (
                        temp_df["key"]
                        .astype(str)
                        .str.strip()
                        .apply(normalize_key)
                    )
                    qty_col = None
                    for col in temp_df.columns:
                        if "qty" in col.lower():
                            qty_col = col
                            break
                    if qty_col:
                        temp_df[qty_col] = pd.to_numeric(
                            temp_df[qty_col],
                            errors="coerce"
                        ).fillna(0)
                        grouped_sales = (
                            temp_df.groupby(
                                "FINAL_KEY",
                                as_index=False
                            )[qty_col]
                            .sum()
                        )
                        sales_map = dict(
                            zip(
                                grouped_sales["FINAL_KEY"],
                                grouped_sales[qty_col]
                            )
                        )
                        customer_sales_values = (
                            df["MATCH_KEY"]
                            .map(sales_map)
                            .fillna(0)
                        )
                        if detected_customer == "CARDINAL":
                            cuso_column = next(
                                (
                                    col for col in sales_df.columns
                                    if re.sub(
                                        r"[^A-Z0-9]",
                                        "",
                                        str(col).upper()
                                    ) == "CUSO"
                                ),
                                None
                            )
                            general_qty_column = next(
                                (
                                    col for col in sales_df.columns
                                    if "qty" in str(col).lower()
                                ),
                                None
                            )
                            if (
                                cuso_column is not None
                                and general_qty_column is not None
                                and "key" in sales_df.columns
                            ):
                                cvs_sales = sales_df.loc[
                                    sales_df[cuso_column]
                                    .astype(str)
                                    .str.contains(
                                        "CVS",
                                        case=False,
                                        na=False,
                                        regex=False
                                    )
                                ].copy()
                                cvs_sales["FINAL_KEY"] = (
                                    cvs_sales["key"]
                                    .astype(str)
                                    .str.strip()
                                    .apply(normalize_key)
                                )
                                cvs_sales[general_qty_column] = pd.to_numeric(
                                    cvs_sales[general_qty_column],
                                    errors="coerce"
                                ).fillna(0)
                                cvs_grouped_sales = cvs_sales.groupby(
                                    "FINAL_KEY",
                                    as_index=False
                                )[general_qty_column].sum()
                                cvs_sales_map = dict(zip(
                                    cvs_grouped_sales["FINAL_KEY"],
                                    cvs_grouped_sales[general_qty_column]
                                ))
                                cvs_fallback_values = (
                                    df["MATCH_KEY"]
                                    .map(cvs_sales_map)
                                    .fillna(0)
                                )
                                use_cvs_fallback = (
                                    pd.to_numeric(
                                        customer_sales_values,
                                        errors="coerce"
                                    ).fillna(0).eq(0)
                                    & cvs_fallback_values.gt(0)
                                )
                                customer_sales_values = (
                                    customer_sales_values.mask(
                                        use_cvs_fallback,
                                        cvs_fallback_values
                                    )
                                )
                        df[column_name] = customer_sales_values
                        # SHOW ONLY FIRST DUPLICATE
                        df[column_name] = (
                            df.groupby("Concatenate")[column_name]
                            .transform(
                                lambda x: [x.iloc[0]] + [""] * (len(x) - 1)
                            )
                        )
                        cols = list(df.columns)
                        if column_name in cols:
                            cols.remove(column_name)
                        if "General Sales Verification" in cols:
                            idx = cols.index(
                                "General Sales Verification"
                            )
                            cols.insert(idx + 1, column_name)
                        else:
                            cols.append(column_name)
                        df = df[cols]
                        print(f"{column_name} added successfully")
                    else:
                        print(f"Qty column missing in {column_name}")
                else:
                    print(f"{column_name} source empty")
            else:
                print("No customer specific sales verification needed")
        except Exception as e:
            print("Customer sales verification failed:", e)
        # SHORT DATED SALES (OTB)  ALWAYS RUNS NOW
        try:
            otb_df_copy = otb_df.copy()
            def normalize_key(val):
                return re.sub(r'[^A-Z0-9]', '', str(val).upper())
            # Build key
            otb_df_copy["FINAL_KEY"] = (
                otb_df_copy["key"]
                .astype(str)
                .str.strip()
                .apply(normalize_key)
            )
            # Clean qty
            otb_df_copy["Qty"] = pd.to_numeric(
                otb_df_copy["Qty"], errors="coerce"
            ).fillna(0)
            # Group
            otb_grouped = (
                otb_df_copy.groupby("FINAL_KEY", as_index=False)["Qty"]
                .sum()
            )
            # Map
            otb_map = dict(zip(otb_grouped["FINAL_KEY"], otb_grouped["Qty"]))
            # Apply
            df["OTB Sales"] = (
                df["MATCH_KEY"].map(otb_map).fillna(0)
            )
            df["OTB Sales"] = df.groupby("Concatenate")[
                "OTB Sales"
            ].transform(lambda x: x.max())
            customer_sales_columns = {
                "MCKESSON": "Mckesson Sales Verification",
                "CENCORA": "Cencora Sales Verification",
                "CARDINAL": "Cardinal Sales Verification",
            }
            customer_sales_column = customer_sales_columns.get(
                str(sales_type).strip().upper(),
                "General Sales Verification"
            )
            if (
                customer_sales_column in df.columns
                and "Customer Comments" in df.columns
            ):
                detected_customer_key = normalize_key(sales_type)
                if otb_sold_to_column is None:
                    print(
                        "OTB customer-specific denial check skipped: "
                        "Sold To Party Desc column is missing"
                    )
                elif detected_customer_key in {"MCKESSON", "CENCORA", "CARDINAL"}:
                    sold_to_matches = otb_df_copy[
                        otb_df_copy[otb_sold_to_column]
                        .astype(str)
                        .apply(normalize_key)
                        .str.contains(
                            re.escape(detected_customer_key),
                            na=False,
                            regex=True
                        )
                    ]
                    if sold_to_matches.empty:
                        print(
                            "OTB customer-specific denial check skipped: "
                            f"no Sold To Party Desc rows matched {sales_type}"
                        )
                    else:
                        customer_otb_grouped = (
                            sold_to_matches
                            .groupby("FINAL_KEY", as_index=False)["Qty"]
                            .sum()
                        )
                        customer_otb_map = dict(zip(
                            customer_otb_grouped["FINAL_KEY"],
                            customer_otb_grouped["Qty"]
                        ))
                        customer_otb_qty = (
                            df["MATCH_KEY"].map(customer_otb_map).fillna(0)
                        )
                        customer_otb_qty = customer_otb_qty.groupby(
                            df["Concatenate"]
                        ).transform("max")
                        customer_sales_qty = pd.to_numeric(
                            df[customer_sales_column],
                            errors="coerce"
                        ).groupby(df["Concatenate"]).transform("max")
                        otb_to_customer_sales = customer_otb_qty.div(
                            customer_sales_qty.where(customer_sales_qty.gt(0))
                        )
                        short_dated_no_return = (
                            df["NDC/UPC"].astype(str).str.match(
                                r"^(?:\d{10,11}|\d{5}-\d{3}-\d{2})$"
                            )
                            & customer_otb_qty.gt(0)
                            & customer_sales_qty.gt(0)
                            & otb_to_customer_sales.gt(0.60)
                            & ~df["Customer Comments"].astype(str).str.contains(
                                "Denied",
                                case=False,
                                na=False
                            )
                        )
                        df.loc[
                            short_dated_no_return,
                            "Customer Comments"
                        ] = (
                            "Denied : Lot sold Short Dated and with a "
                            "condition of No Return"
                        )
                        print(
                            "Short-dated customer-matched OTB no-return denials:",
                            int(short_dated_no_return.sum())
                        )
            # POSITION FIX (dynamic placement)
            cols = list(df.columns)
            cols.remove("OTB Sales")
            if sales_type == "MCKESSON" and "Mckesson Sales Verification" in cols:
                idx = cols.index("Mckesson Sales Verification")
                cols.insert(idx + 1, "OTB Sales")
            elif sales_type == "CENCORA" and "Cencora Sales Verification" in cols:
                idx = cols.index("Cencora Sales Verification")
                cols.insert(idx + 1, "OTB Sales")
            elif "General Sales Verification" in cols:
                idx = cols.index("General Sales Verification")
                cols.insert(idx + 1, "OTB Sales")
            df = df[cols]
        except Exception as e:
            print("OTB Sales failed:", e)
            # COLD STORAGE (NDC BASED VLOOKUP)
            # try:
                # cold_df_copy = cold_df.copy()
                # # Clean PDF NDC
                # df["NDC_MATCH"] = df["NDC/UPC"].astype(str).str.strip()
                # # Detect value column (auto)
                # value_col = None
                # for col in cold_df_copy.columns:
                #     if col != "NDC_MATCH":
                #         value_col = col
                #         break
                # if not value_col:
                #     print("No value column found in Cold Storage file")
                #     df["Cold Storage"] = ""
                # else:
                #     # Convert to numeric if needed
                #     cold_df_copy[value_col] = pd.to_numeric(
                #         cold_df_copy[value_col], errors="coerce"
                #     ).fillna(0)
                #     # Create mapping (NDC → value)
                #     cold_map = dict(zip(
                #         cold_df_copy["NDC_MATCH"],
                #         cold_df_copy[value_col]
                #     ))
                #     # Apply mapping
                #     df["Cold Storage"] = df["NDC_MATCH"].map(cold_map).fillna("")
                # POSITION COLUMN (AFTER SHORT DATED)
        #         cols = list(df.columns)
        #         if "Cold Storage" in cols:
        #             cols.remove("Cold Storage")
        #             if "OTB Sales" in cols:
        #                 idx = cols.index("OTB Sales")
        #                 cols.insert(idx + 1, "Cold Storage")
        #             else:
        #                 cols.append("Cold Storage")
        #             df = df[cols]
        #     except Exception as e:
        #         print(" Cold Storage failed:", e)
        #         # POSITION COLUMN (AFTER SHORT DATED)
        #         cols = list(df.columns)
        #         if "Cold Storage" in cols:
        #             cols.remove("Cold Storage")
        #             if "OTB Sales" in cols:
        #                 idx = cols.index("OTB Sales")
        #                 cols.insert(idx + 1, "Cold Storage")
        #             else:
        #                 cols.append("Cold Storage")
        #             df = df[cols]
        #     except Exception as e:
        #         print("Cold Storage failed:", e)                         
        # except Exception as e:
        #     print("McKesson Sales Verification failed    :", e)
    except Exception as e:
        print("GSV failed:", e)      
        # COLUMN POSITION (AFTER DATE CHECK)
        cols = list(df.columns)
        if "General Sales Verification" in cols:
            cols.remove("General Sales Verification")
            if "Date Check" in cols:
                idx = cols.index("Date Check")
                cols.insert(idx + 1, "General Sales Verification")
        df = df[cols]
    except Exception as e:
        print("General Sales Verification failed:", e)           
        # COLUMN POSITION (VERY IMPORTANT - YOUR REQUIRED STRUCTURE)
        if "SAP Expiry Date" in cols:
            cols.remove("SAP Expiry Date")
            # Place AFTER Concatenate (as per your requirement)
            if "Concatenate" in cols:
                idx = cols.index("Concatenate")
                cols.insert(idx + 1, "SAP Expiry Date")
        df = df[cols]
except Exception as e:
    print("SAP Expiry merge failed:", e)    
# Preserve repeated invoice lines, even when all parsed fields are identical.
try:
    df["NDC/UPC"] = df["NDC/UPC"].astype(str).str.strip()
    df["LOT#"] = df["LOT#"].astype(str).str.strip()
    df["EXP.DATE"] = df["EXP.DATE"].astype(str).str.strip()
except Exception as e:
    print("Parsed invoice row normalization failed:", e)
# FINAL SAFE GSV FIX (AFTER ALL OPERATIONS)
try:
    # Step 1: Capture correct values BEFORE fixing
    gsv_map = (
        df[df["General Sales Verification"] != 0]
        .groupby("Concatenate")["General Sales Verification"]
        .first()
        .to_dict()
    )
    # Step 2: Fill missing/blank rows using map
    df["General Sales Verification"] = df.apply(
        lambda row: gsv_map.get(row["Concatenate"], row["General Sales Verification"]),
        axis=1
    )
except Exception as e:
    print("Final GSV fix failed:", e)    
# FINAL FIX FOR CENCORA + SHORT DATED (DUPLICATES)
try:
    # for col in ["Cencora Sales Verification", "Short dated Sales"]:
    for col in ["Cencora Sales Verification", "OTB Sales", "Cold Storage"]:
        if col in df.columns:
            df[col] = df.groupby("Concatenate")[col].transform(lambda x: x.max())
except Exception as e:
    print("Final duplicate fix failed:", e)
# FINAL COLUMN ORDER FIX
try:
    cols = list(df.columns)
    def move_after(target, reference):
        if target in cols and reference in cols:
            cols.remove(target)
            idx = cols.index(reference)
            cols.insert(idx + 1, target)
    move_after("6 Months Expiry Check (this should be positive)", "Date Check")
    move_after("12 months Expiry Check (this should be negative)",
               "6 Months Expiry Check (this should be positive)")
    move_after("General Sales Verification",
               "12 months Expiry Check (this should be negative)")
    df = df[cols]
except Exception as e:
    print("Column reorder failed:", e)    
# FILL SAME VALUES FOR SAME NDC + LOT (FINAL FIX)
try:
    group_key = "Concatenate"
    # Columns you want to propagate (add/remove if needed)
    cols_to_fill = [
        "General Sales Verification",
        "Mckesson Sales Verification",
        "Cencora Sales Verification",
        "Cardinal Sales Verification",
        "OTB Sales",
        "Cold Storage",
        "SAP Expiry Date",
        "Date Check",
        "6 Months Expiry Check (this should be positive)",
        "12 months Expiry Check (this should be negative)"
    ]
    for col in cols_to_fill:
        if col in df.columns:
            df[col] = df.groupby(group_key)[col].transform(
                lambda x: x.ffill().bfill()
            )
except Exception as e:
    print("Final duplicate fill fix failed:", e)
# FINAL FILTER → KEEP ONLY ORIGINAL PDF ROWS
before = len(df)
df["PDF_ROW_ID"] = pd.to_numeric(df["PDF_ROW_ID"], errors="coerce")
df = df.sort_values("PDF_ROW_ID").drop_duplicates(subset=["PDF_ROW_ID"], keep="first")
after = len(df)
# SAVE ALWAYS (WITH HEADER METADATA)
df.drop(columns=["SOURCE_PDF", "VENDOR"], errors="ignore", inplace=True)
df.drop(columns=["MATCH_KEY"], inplace=True, errors="ignore")
df.drop(columns=["PDF_ROW_ID"], inplace=True, errors="ignore")
df.drop(columns=["Prefix","Group"], inplace=True, errors="ignore")

# ADD THIS LINE HERE
df["SAP Expiry Date"] = pd.to_datetime(
    df["SAP Expiry Date"], errors="coerce"
).dt.strftime("%m/%d/%Y")
# COLD STORAGE (EXACT NDC MATCH - NO FORMAT CHANGE)
try:
    # cold_df_copy = cold_df.copy()
    # cold_ndc_set = set(cold_df_copy["NDC_MATCH"])
    # df["NDC_MATCH"] = df["SAP NDC"].apply(normalize_ndc)
    # cold_match = df["NDC_MATCH"].ne("") & df["NDC_MATCH"].isin(cold_ndc_set)
    # df["Cold Storage"] = "NA"
    # df.loc[cold_match, "Cold Storage"] = df.loc[cold_match, "SAP NDC"]
    # POSITION COLUMN (AFTER SHORT DATED)
    cols = list(df.columns)
    if "Cold Storage" in cols:
        cols.remove("Cold Storage")
        if "OTB Sales" in cols:
            idx = cols.index("OTB Sales")
            cols.insert(idx + 1, "Cold Storage")
        else:
            cols.append("Cold Storage")
        df = df[cols]
    # Cleanup
    df.drop(columns=["NDC_MATCH"], inplace=True, errors="ignore")
except Exception as e:
    print("Cold Storage failed:", e)
# FINAL SALES COLUMN ORDER FIX (DYNAMIC & CLEAN)
try:
    cols = list(df.columns)
    def move_after(target, reference):
        if target in cols and reference in cols:
            cols.remove(target)
            idx = cols.index(reference)
            cols.insert(idx + 1, target)
    # Step 1: Ensure General Sales Verification is base
    base_col = "General Sales Verification"
    # Step 2: Move all sales columns AFTER General Sales Verification
    sales_columns = [
        "Mckesson Sales Verification",
        "Cencora Sales Verification",
        "Cardinal Sales Verification"
    ]
    last_ref = base_col
    for col in sales_columns:
        if col in cols:
            move_after(col, last_ref)
            last_ref = col  # chain placement
    # Step 3: Move Short dated after last sales column
    if "OTB Sales" in cols:
        move_after("OTB Sales", last_ref)
        last_ref = "OTB Sales"
    # Step 4: Move Cold Storage after Short dated
    if "Cold Storage" in cols:
        move_after("Cold Storage", last_ref)
    # Apply final order
    df = df[cols]
except Exception as e:
    print("Final Sales Column reorder failed:", e)
    df = df[
    df["NDC/UPC"].notna() &
    (df["NDC/UPC"].astype(str).str.strip() != "") &
    (df["NDC/UPC"].astype(str).str.contains("Standard pricing", case=False))
    ]
# SAFE SALES COLUMN NUMERIC CONVERSION
sales_columns = [
    "General Sales Verification",
    "Mckesson Sales Verification",
    "Cencora Sales Verification",
    "Cardinal Sales Verification"
]
for col in sales_columns:
    if col in df.columns:
        df[col] = pd.to_numeric(
            df[col],
            errors="coerce"
        ).fillna(0)
# FIX → DUPLICATE SALES VALUES (MCKESSON / CENCORA / CARDINAL)
try:
    # ONLY use columns that actually exist
    sales_cols = [
        col for col in [
            "Mckesson Sales Verification",
            "Cencora Sales Verification",
            "Cardinal Sales Verification"
        ] if col in df.columns
    ]
    if "Concatenate" in df.columns and sales_cols:
        # CORE FIX → propagate SAME value across duplicates
        for col in sales_cols:
            df[col] = df.groupby("Concatenate")[col].transform(
                lambda x: x.replace(0, pd.NA).ffill().bfill()
            )
        # Fill remaining NA with 0
        df[sales_cols] = df[sales_cols].fillna(0)
except Exception as e:
    print("Sales duplicate fix failed:", e) 
# FORCE FLOAT TYPES
force_float_cols = [
    "EXTENDED COST",
    "Denied",
    "Amount approved by Lifestar",
    "Price Variance",
    "Lifestar vs Customer",
    "Total Approved vs Claimed",
    "Unit Price approved by Lifestar"
]
for col in force_float_cols:
    if col in df.columns:
        df[col] = pd.to_numeric(
            df[col]
            .astype(str)
            .str.replace(r"[$,]", "", regex=True)
            .str.strip(),
            errors="coerce"
        ).fillna(0.0).astype(float)
        df[col] = df[col].map(round_money)
# HANDLE DENIED NDC LOGIC
try:
    calc_columns = [
        "EXTENDED COST",
        "Denied",
        "Amount approved by Lifestar",
        "Price Variance",
        "Lifestar vs Customer",
        "Total Approved vs Claimed",
        "Unit Price approved by Lifestar"
    ]
    for col in calc_columns:
        if col in df.columns:
            df[col] = pd.to_numeric(
                df[col]
                .astype(str)
                .str.replace(r"[$,]", "", regex=True)
                .str.strip(),
                errors="coerce"
            ).fillna(0.0)
    # Detect denied rows
    denied_mask = (
        df["Customer Comments"]
        .astype(str)
        .str.contains("Denied", case=False, na=False)
    )
    # Claimed Amount
    claimed_amount = pd.to_numeric(
        df.loc[denied_mask, "EXTENDED COST"]
        .astype(str)
        .str.replace(r"[$,]", "", regex=True),
        errors="coerce"
    ).fillna(0.0)
    # Apply denied logic
    # Unit Price approved by Lifestar = 0
    df.loc[denied_mask, "Unit Price approved by Lifestar"] = 0.0
    # Amount approved = 0
    df.loc[denied_mask, "Amount approved by Lifestar"] = 0.0
    # Denied = Full claimed amount
    df.loc[denied_mask, "Denied"] = claimed_amount
    # Price Variance = 0
    df.loc[denied_mask, "Price Variance"] = 0.0
    # Lifestar vs Customer
    df.loc[denied_mask, "Lifestar vs Customer"] = -claimed_amount
    # Total Approved vs Claimed
    df.loc[denied_mask, "Total Approved vs Claimed"] = -claimed_amount
except Exception as e:
    print("Denied logic failed:", e)          
# FINAL CUSTOMER COST OVERRIDE
# Any remaining negative variance must use the customer's unit cost.
try:
    final_unit_cost = customer_unit_costs(df)
    final_variance = pd.to_numeric(df["Price Variance"], errors="coerce")
    final_quantity = pd.to_numeric(df["Quantity"], errors="coerce")
    final_not_denied = ~df["Customer Comments"].astype(str).str.contains(
        "Denied", case=False, na=False
    )
    final_mask = (
        (final_variance < 0)
        & final_unit_cost.notna()
        & final_not_denied
    )
    df.loc[final_mask, "Unit Price approved by Lifestar"] = final_unit_cost[final_mask].map(round_money)
    df.loc[final_mask, "Amount approved by Lifestar"] = pd.Series(
        [
            multiply_money(price, quantity)
            for price, quantity in zip(
                final_unit_cost[final_mask],
                final_quantity[final_mask]
            )
        ],
        index=df.index[final_mask]
    )
    df.loc[final_mask, "Price Variance"] = 0.0
    df.loc[final_mask, "Customer Comments"] = (
        "Customer Pricing approved as Standard Pricing was Higher"
    )
    if "Lifestar vs Customer" in df.columns:
        df.loc[final_mask, "Lifestar vs Customer"] = 0.0
except Exception as e:
    print("Final customer cost override failed:", e)
# FINAL APPROVED AMOUNT CALCULATION
try:
    def calculate_approved_amount(row):
        try:
            unit_price = Decimal(str(row["Unit Price approved by Lifestar"]))
            quantity = Decimal(str(row["Quantity"]))
            return float(
                (unit_price * quantity).quantize(
                    Decimal("0.01"),
                    rounding=ROUND_HALF_UP
                )
            )
        except (InvalidOperation, TypeError, ValueError):
            return ""

    df["Amount approved by Lifestar"] = df.apply(
        calculate_approved_amount,
        axis=1
    )
except Exception as e:
    print("Final approved amount calculation failed:", e)
# TOTAL ROW BEFORE SUMMARY
try:
    # Columns you want totals for
    total_columns = [
        "EXTENDED COST",
        "Quantity",
        "Amount approved by Lifestar",
        "Denied",
        "Price Variance"
    ]
    # Convert columns safely to numeric
    for col in total_columns:
        if col in df.columns:
            df[col] = pd.to_numeric(
                df[col]
                .astype(str)
                .str.replace(r"[$,]", "", regex=True)
                .str.strip(),
                errors="coerce"
            ).fillna(0)
    # Create empty total row
    total_row = {col: "" for col in df.columns}
    # Label
    total_row["DESCRIPTION"] = "TOTAL"
    total_row["Total Approved vs Claimed"] = ""
    # Add totals dynamically
    for col in total_columns:
        if col in df.columns:
            total_row[col] = (
                f"{df[col].sum():.4f}"
                if col == "Quantity"
                else sum_money(df[col])
            )
    # Find summary start row
    insert_index = len(df)
    if "DESCRIPTION" in df.columns:
        for i, val in enumerate(df["DESCRIPTION"].astype(str)):
            if any(x in val for x in [
                "Sub-Total",
                "Total Due",
                "Piece Processing Fee",
                "Total Rx"
            ]):
                insert_index = i
                break
    # Insert total row BEFORE summary
    df = pd.concat([
        df.iloc[:insert_index],
        pd.DataFrame([total_row]),
        df.iloc[insert_index:]
    ], ignore_index=True)
except Exception as e:
    print("⚠ Total row creation failed:", e)    
# GET SUMMARY DATA
raw_summary_data, _ = extract_inmar_summary(pdf_path)
# Retain footer data for calculations only; the invoice summary is not exported below the table.
summary_data = []
right_summary_rows = []
processing_fee_amount = 0.0
customer_is_mckesson = "MCKESSON" in str(customer_name or "").upper() or "MCKESSON" in str(remit_to or "").upper()
processing_fee_rows = [
    row for row in raw_summary_data
    if "processing fee" in str(row.get("DESCRIPTION", "")).casefold()
]
processing_fee_total_rows = [
    row for row in processing_fee_rows
    if "sub-total" in str(row.get("DESCRIPTION", "")).casefold()
    or "total processing fee" in str(row.get("DESCRIPTION", "")).casefold()
]
if processing_fee_rows:
    fee_row = (
        processing_fee_total_rows[-1]
        if processing_fee_total_rows
        else processing_fee_rows[-1]
    )
    processing_fee_amount = pd.to_numeric(
        str(fee_row.get("EXTENDED COST", ""))
        .replace("$", "")
        .replace(",", "")
        .strip(),
        errors="coerce"
    )
    if pd.isna(processing_fee_amount):
        processing_fee_amount = 0.0
# FINAL RIGHT SUMMARY CALCULATION
try:
    # CLEAN APPROVED COLUMN
    approved_series = pd.to_numeric(
        df["Amount approved by Lifestar"]
        .astype(str)
        .str.replace(r"[$,]", "", regex=True)
        .str.strip(),
        errors="coerce"
    ).fillna(0.0)
    # CLEAN STATE COLUMN
    state_series = (
        df["State"]
        .fillna("")
        .astype(str)
        .str.strip()
    )
    # KEEP ONLY BLANK STATE ROWS
    non_state_mask = (
        state_series == ""
    )
    # REMOVE TOTAL ROWS
    total_mask = (
        df["DESCRIPTION"]
        .fillna("")
        .astype(str)
        .str.upper()
        .str.strip()
        != "TOTAL"
    )
    # KEEP ONLY PRODUCT ROWS
    ndc_mask = (
        df["NDC/UPC"]
        .fillna("")
        .astype(str)
        .str.strip()
        != ""
    )
    # FINAL FILTER
    final_mask = (
        non_state_mask
        &
        total_mask
        &
        ndc_mask
    )
    # FINAL TOTAL
    approved_total = sum_money(approved_series.loc[final_mask])
    approved_quantity_total = pd.to_numeric(
        df.loc[final_mask, "Quantity"], errors="coerce"
    ).fillna(0).sum()
    print(
        "FINAL Approved Total:",
        approved_total
    )
    # Update the right summary without changing the invoice summary on the left.
    for row in right_summary_rows:
        description = str(
            row.get("DESCRIPTION", "")
        ).strip().casefold()
        if "total rx regular pieces processed" in description:
            row["Quantity"] = approved_quantity_total
        elif (
            description in {"sub-total", "total due"}
            or "sub-total rx piece processed value" in description
            or "sub-total rx regular piece processed value" in description
        ):
            row["Amount approved by Lifestar"] = approved_total
            print(
                "Updated Summary:",
                approved_total
            )
except Exception as e:
    print(
        "Final summary calculation failed:",
        e
    )
# Do not append blank padding or the invoice footer summary below the total.
# APPLY #N/A ONLY TO VALID DATA ROWS
cols_to_fix = [
    "SAP Expiry Date",
    "Date Check",
    "6 Months Expiry Check (this should be positive)",
    "12 months Expiry Check (this should be negative)",
    "General Sales Verification",
    "Mckesson Sales Verification",
    "OTB Sales",
]
for index, row in df.iterrows():
    # Skip completely blank rows
    if all(pd.isna(x) or str(x).strip() == "" for x in row.values):
        continue
    # Skip summary rows
    row_text = " ".join([str(x) for x in row.values])
    if any(keyword in row_text for keyword in [
        "Sub-Total",
        "Total",
        "Processing Fee",
        "Piece"
    ]):
        continue
    # Process ONLY real data rows
    for col in cols_to_fix:
        if col in df.columns:
            val = row[col]
            if pd.isna(val) or str(val).strip() == "":
                df.at[index, col] = "#N/A"
                # REMOVE INVALID ROWS
if (
    str(prefix_value).strip().upper() == "KSP"
    and "Contract Price" in df.columns
    and "Customer Comments" in df.columns
):
    ksp_contract_rows = pd.to_numeric(
        df["Contract Price"], errors="coerce"
    ).notna()
    not_denied_rows = ~df["Customer Comments"].astype(str).str.contains(
        "Denied", case=False, na=False
    )
    df.loc[
        ksp_contract_rows & not_denied_rows,
        "Customer Comments"
    ] = "Kaiser Direct Pricing Given"
if "State" in df.columns and not df["State"].fillna("").astype(str).str.strip().ne("").any():
    df.drop(columns=["State"], inplace=True)
df["__Contract Price Available"] = (
    pd.to_numeric(df["Contract Price"], errors="coerce").notna()
    if "Contract Price" in df.columns
    else False
)
final_columns = [
    "State",
    "NDC/UPC",
    "DESCRIPTION",
    "LOT#",
    "EXP.DATE",
    "F/P/E",
    "QTY",
    "PARTIAL",
    "UNIT COST",
    "EXTENDED COST",
    "Dosage",
    "Quantity",
    "Unit Price approved by Lifestar",
    "Amount approved by Lifestar",
    "Denied",
    "Price Variance",
    "Customer Comments",
    "__Contract Price Available",
    "Lifestar vs Customer",
    "Total Approved vs Claimed",
    "Concatenate",
    "SAP NDC",
    "SAP Expiry Date",
    "Date Check",
    "6 Months Expiry Check (this should be positive)",
    "12 months Expiry Check (this should be negative)",
    "General Sales Verification",
    "Mckesson Sales Verification",
    "Cencora Sales Verification",
    "Cardinal Sales Verification",
    "OTB Sales",
    "Cold Storage"
]
# keep only existing columns safely
if "Total Approved vs Claimed" not in df.columns:
    df["Total Approved vs Claimed"] = ""
final_columns = [col for col in final_columns if col in df.columns]
df = df[final_columns]
try:
    # Ensure column exists
    if "Customer Comments" not in df.columns:
        df["Customer Comments"] = ""
    df["Customer Comments"] = df["Customer Comments"].fillna("").astype(str)
    # STEP 1: STRONG ITEM ROW CHECK (NDC must be numeric-like)
    is_item_row = df["NDC/UPC"].astype(str).str.match(r"^(?:\d{10,11}|\d{5}-\d{3}-\d{2})$")
    # STEP 2: SUMMARY ROW DETECTION (VERY STRICT)
    summary_keywords = [
        "Sub-Total",
        "Total",
        "Processing Fee",
        "Piece"
    ]
    is_summary_row = df["DESCRIPTION"].astype(str).str.contains(
        "|".join(summary_keywords),
        case=False,
        na=False
    )
    # Keep pricing comments selected during the contract/standard lookup.
    # Clear comments from summary rows only.
    df.loc[
        is_summary_row,
        "Customer Comments"
    ] = ""
except Exception as e:
    print("Final fallback comment failed:", e)
try:
    sales_cols = [
        "General Sales Verification",
        "Mckesson Sales Verification",
        "Cencora Sales Verification",
        "Cardinal Sales Verification"
    ]
    sales_cols = [col for col in sales_cols if col in df.columns]
    if sales_cols:
        # Ensure column exists
        if "Customer Comments" not in df.columns:
            df["Customer Comments"] = ""
        df["Customer Comments"] = df["Customer Comments"].fillna("").astype(str)
        # VALID ROWS ONLY (STRICT FILTER)
        valid_rows = (
            df["NDC/UPC"].notna() &
            df["NDC/UPC"].astype(str).str.match(r"^(?:\d{10,11}|\d{5}-\d{3}-\d{2})$")
        )
        # Convert ONLY product rows (CRITICAL FIX)
        for col in sales_cols:
            df.loc[valid_rows, col] = pd.to_numeric(
                df.loc[valid_rows, col], errors="coerce"
            ).fillna(0)
        # VALID ROWS ONLY (STRICT FILTER)
        valid_rows = (
            df["NDC/UPC"].notna() &
            df["NDC/UPC"].astype(str).str.match(r"^(?:\d{10,11}|\d{5}-\d{3}-\d{2})$")
        )
        # ANY SALES COLUMN = 0
        sales_zero = df[sales_cols].fillna(0).eq(0).any(axis=1)
        # DO NOT TOUCH ALREADY DENIED
        not_denied = ~df["Customer Comments"].str.contains("Denied", case=False, na=False)
        # FINAL MASK
        mask = valid_rows & sales_zero & not_denied
        # APPLY ONLY COMMENT (NO EXTRA COLUMN, NO STRUCTURE CHANGE)
        df.loc[mask, "Customer Comments"] = "Denied: Sale could not be verified"
        # OPTIONAL (only if your logic expects this)
        df.loc[mask, "Unit Price approved by Lifestar"] = 0
except Exception as e:
    print("⚠ Sales verification fix failed:", e)
# HARD CLEAN: REMOVE ALL SALES VALUES FROM NON-PRODUCT ROWS
try:
    if sales_cols:
        # Identify NON-product rows (subtotal, totals, blank rows)
        non_product_rows = ~(
            df["NDC/UPC"].notna() &
            df["NDC/UPC"].astype(str).str.match(r"^(?:\d{10,11}|\d{5}-\d{3}-\d{2})$")
        )
        for col in sales_cols:
            # FORCE CLEAR everything in subtotal rows
            df.loc[non_product_rows, col] = ""
except Exception as e:
    print("⚠ Subtotal cleanup failed:", e)
# FINAL CLEANUP FOR TOTAL ROW
try:
    total_idx_list = df.index[
        df["DESCRIPTION"].astype(str).str.upper() == "TOTAL"
    ].tolist()
    if total_idx_list:
        total_idx = total_idx_list[0]
        # Force ALL unused columns blank
        for col in df.columns:
            # Keep only these columns populated
            allowed_columns = [
                "DESCRIPTION",
                "QTY",
                "UNIT COST",
                "EXTENDED COST",
                "Quantity",
                "Amount approved by Lifestar",
                "Denied",
                "Price Variance"
            ]
            if col not in allowed_columns:
                df.at[total_idx, col] = ""
        # Remove any remaining Excel-like errors
        df = df.replace([
            "#N/A",
            "#VALUE!",
            "#REF!",
            "#DIV/0!",
            "nan",
            "NaN",
            "NaT",
            None
        ], "")
except Exception as e:
    print("Final TOTAL cleanup failed:", e)
# Keep four decimal places for every numeric Quantity cell in the export.
if "Quantity" in df.columns:
    numeric_quantity = pd.to_numeric(df["Quantity"], errors="coerce")
    numeric_quantity_mask = numeric_quantity.notna()
    df.loc[numeric_quantity_mask, "Quantity"] = numeric_quantity[numeric_quantity_mask].map(
        lambda value: f"{value:.4f}"
    )
# FINAL AMOUNT RECALCULATION AFTER ALL PRICE OVERRIDES
try:
    def calculate_final_amount(row):
        try:
            unit_price = Decimal(str(row["Unit Price approved by Lifestar"]))
            quantity = Decimal(str(row["Quantity"]))
            return float(
                (unit_price * quantity).quantize(
                    Decimal("0.01"),
                    rounding=ROUND_HALF_UP
                )
            )
        except (InvalidOperation, TypeError, ValueError):
            return ""

    df["Amount approved by Lifestar"] = df.apply(
        calculate_final_amount,
        axis=1
    )
except Exception as e:
    print("Final amount recalculation failed:", e)
# FINAL LIFESTAR VS CUSTOMER CALCULATION
try:
    final_approved_price = pd.to_numeric(
        df["Unit Price approved by Lifestar"], errors="coerce"
    )
    final_customer_cost = customer_unit_costs(df)
    df["Lifestar vs Customer"] = (
        final_approved_price - final_customer_cost
    ).map(round_money)
  
except Exception as e:
    print("Final Lifestar vs Customer calculation failed:", e)
# FINAL TOTAL OF APPROVED AMOUNTS
try:
    final_amounts = pd.to_numeric(
        df["Amount approved by Lifestar"], errors="coerce"
    ).fillna(0)

    
    product_rows = df["NDC/UPC"].astype(str).str.match(
        r"^(?:\d{10,11}|\d{5}-\d{3}-\d{2})$"
    )
    approved_total = sum_money(final_amounts.loc[product_rows])
    total_rows = df.index[
        df["DESCRIPTION"].astype(str).str.upper().str.strip() == "TOTAL"
    ]
    if len(total_rows):
        df.loc[total_rows[0], "Amount approved by Lifestar"] = approved_total
        df.loc[total_rows[0], "Total Approved vs Claimed"] = ""
    print("FINAL Approved Total:", approved_total)
except Exception as e:
    print("Final approved total failed:", e)
# FINAL EXPORTED AMOUNTS AND VARIANCE
try:
    claimed_column = (
        "EXTENDED COST"
        if "EXTENDED COST" in df.columns
        else "EXTENDED_PRICE"
        if "EXTENDED_PRICE" in df.columns
        else None
    )
    if claimed_column:
        product_rows = df["NDC/UPC"].astype(str).str.match(
            r"^(?:\d{10,11}|\d{5}-\d{3}-\d{2})$"
        )
        final_unit_prices = pd.to_numeric(
            df["Unit Price approved by Lifestar"], errors="coerce"
        )
        final_quantities = pd.to_numeric(df["Quantity"], errors="coerce")
        final_approved_amounts = pd.Series(
            [
                multiply_money(price, quantity)
                for price, quantity in zip(
                    final_unit_prices, final_quantities
                )
            ],
            index=df.index
        )
        df.loc[product_rows, "Amount approved by Lifestar"] = (
            final_approved_amounts[product_rows]
        )
        final_claimed_amounts = pd.to_numeric(
            df[claimed_column]
            .astype(str)
            .str.replace(r"[$,]", "", regex=True)
            .str.strip(),
            errors="coerce"
        )
        df["Total Approved vs Claimed"] = ""
        df.loc[product_rows, "Total Approved vs Claimed"] = (
            final_approved_amounts[product_rows]
            - final_claimed_amounts[product_rows]
        ).map(round_money)
        total_rows = df["DESCRIPTION"].astype(str).str.strip().str.upper().eq("TOTAL")
        if total_rows.any():
            df.loc[total_rows, "Amount approved by Lifestar"] = sum_money(
                final_approved_amounts[product_rows]
            )
            df.loc[total_rows, "Total Approved vs Claimed"] = ""
        summary_rows_mask = df["DESCRIPTION"].astype(str).str.contains(
            r"^(?:TOTAL|SUB-TOTAL|TOTAL APPROVED AMOUNT|PRODUCT TOTAL|PROCESSING FEE|TOTAL DUE)",
            case=False,
            na=False
        )
        if summary_rows_mask.any():
            df.loc[summary_rows_mask, "Total Approved vs Claimed"] = ""
        total_rows = df["DESCRIPTION"].astype(str).str.strip().str.upper().eq("TOTAL")
        if total_rows.any():
            df.loc[total_rows, "Total Approved vs Claimed"] = ""
        # Keep the total row itself blank even if it was re-created earlier.
        total_rows = df["DESCRIPTION"].astype(str).str.strip().str.upper().eq("TOTAL")
        if total_rows.any():
            df.loc[total_rows, "Total Approved vs Claimed"] = ""
except Exception as e:
    print("Final export amount/variance calculation failed:", e)
# Reapply denied-sale amounts after all final amount calculations.
try:
    sale_not_verified = df["Customer Comments"].astype(str).str.contains(
        "Denied: Sale could not be verified",
        case=False,
        na=False
    )
    claimed_column = (
        "EXTENDED COST"
        if "EXTENDED COST" in df.columns
        else "EXTENDED_PRICE"
        if "EXTENDED_PRICE" in df.columns
        else None
    )
    if sale_not_verified.any() and claimed_column:
        denied_claimed_amount = pd.to_numeric(
            df.loc[sale_not_verified, claimed_column]
            .astype(str)
            .str.replace(r"[$,]", "", regex=True)
            .str.strip(),
            errors="coerce"
        ).fillna(0.0).map(round_money)
        df.loc[sale_not_verified, "Unit Price approved by Lifestar"] = 0.0
        df.loc[sale_not_verified, "Amount approved by Lifestar"] = 0.0
        df.loc[sale_not_verified, "Denied"] = denied_claimed_amount
        df.loc[sale_not_verified, "Price Variance"] = 0.0
        df.loc[sale_not_verified, "Lifestar vs Customer"] = -denied_claimed_amount
        df.loc[sale_not_verified, "Total Approved vs Claimed"] = -denied_claimed_amount
except Exception as e:
    print("Final unverified-sales denial calculation failed:", e)
# Normalize every monetary result after all scenario-specific overrides.
money_columns = [
    "UNIT COST",
    "UNIT_PRICE",
    "EXTENDED COST",
    "EXTENDED_PRICE",
    "Contract Price",
    "Standard Price",
    "Unit Price approved by Lifestar",
    "Amount approved by Lifestar",
    "Denied",
    "Price Variance",
    "Lifestar vs Customer",
    "Total Approved vs Claimed"
]
for column in money_columns:
    if column in df.columns:
        numeric_values = pd.to_numeric(
            df[column]
            .astype(str)
            .str.replace(r"[$,]", "", regex=True)
            .str.strip(),
            errors="coerce"
        )
        df[column] = numeric_values.map(round_money)
# Rebuild the TOTAL row from final product values after all overrides.
try:
    subtotal_mask = df["DESCRIPTION"].astype(str).str.strip().str.upper().eq(
        "SUB-TOTAL"
    )
    df = df.loc[~subtotal_mask].copy()
    total_rows = df.index[
        df["DESCRIPTION"].astype(str).str.strip().str.upper().eq("TOTAL")
    ]
    product_rows = df["NDC/UPC"].astype(str).str.match(
        r"^(?:\d{10,11}|\d{5}-\d{3}-\d{2})$"
    )
    claimed_column = (
        "EXTENDED COST"
        if "EXTENDED COST" in df.columns
        else "EXTENDED_PRICE"
        if "EXTENDED_PRICE" in df.columns
        else None
    )
    total_columns = [
        claimed_column,
        "Quantity",
        "Amount approved by Lifestar",
        "Denied",
        "Price Variance"
    ]
    rounding_difference = 0.0
    rounding_off_row = None
    if len(total_rows):
        for column in (column for column in total_columns if column and column in df.columns):
            values = pd.to_numeric(
                df.loc[product_rows, column]
                .astype(str)
                .str.replace(r"[$,]", "", regex=True)
                .str.strip(),
                errors="coerce"
            ).fillna(0)
            total_value = values.sum()
            df.loc[total_rows, column] = (
                f"{total_value:.4f}"
                if column == "Quantity"
                else sum_money(values)
            )
        if claimed_column:
            total_claimed = pd.to_numeric(
                df.loc[total_rows[0], claimed_column], errors="coerce"
            )
            total_approved = pd.to_numeric(
                df.loc[total_rows[0], "Amount approved by Lifestar"],
                errors="coerce"
            )
            total_denied = pd.to_numeric(
                df.loc[total_rows[0], "Denied"], errors="coerce"
            )
            total_variance = pd.to_numeric(
                df.loc[total_rows[0], "Price Variance"], errors="coerce"
            )
            reconciliation_total = sum(
                0.0 if pd.isna(value) else float(value)
                for value in (
                    total_approved,
                    total_denied,
                    total_variance
                )
            )
            rounding_difference = round_money(
                (0.0 if pd.isna(total_claimed) else float(total_claimed))
                - reconciliation_total
            )
            if rounding_difference:
                rounding_off_row = {
                    column: "" for column in df.columns
                }
                rounding_off_row["DESCRIPTION"] = "Rounding off"
                rounding_off_row["Amount approved by Lifestar"] = (
                    rounding_difference
                )
        has_processing_fee = (
            bool(processing_fee_rows)
            and claimed_column is not None
            and round_money(processing_fee_amount) != 0
        )
        if claimed_column and (has_processing_fee or rounding_off_row is not None):
            product_total_index = int(total_rows[0])
            product_total_row = df.loc[product_total_index].copy()
            df.loc[total_rows, "DESCRIPTION"] = "TOTAL"

            product_claimed = pd.to_numeric(
                product_total_row.get(claimed_column, 0), errors="coerce"
            )
            product_approved = pd.to_numeric(
                product_total_row.get("Amount approved by Lifestar", 0),
                errors="coerce"
            )
            product_denied = pd.to_numeric(
                product_total_row.get("Denied", 0), errors="coerce"
            )
            product_claimed = 0 if pd.isna(product_claimed) else product_claimed
            product_approved = 0 if pd.isna(product_approved) else product_approved
            product_denied = 0 if pd.isna(product_denied) else product_denied

            processing_fee_row = {column: "" for column in df.columns}
            processing_fee_row["DESCRIPTION"] = "Processing Fee"
            processing_fee_row[claimed_column] = round_money(processing_fee_amount)
            if customer_is_mckesson:
                processing_fee_row["Amount approved by Lifestar"] = round_money(
                    processing_fee_amount
                )
            else:
                processing_fee_row["Denied"] = round_money(processing_fee_amount)

            subtotal_row = {column: "" for column in df.columns}
            subtotal_row["DESCRIPTION"] = "Total Approved Amount"
            subtotal_row["QTY"] = product_total_row.get("QTY", "")
            subtotal_row["Quantity"] = product_total_row.get("Quantity", "")
            subtotal_row[claimed_column] = sum_money([
                product_claimed,
                processing_fee_amount
            ])
            subtotal_row["Amount approved by Lifestar"] = sum_money([
                product_approved,
                rounding_difference,
                processing_fee_amount if customer_is_mckesson else 0
            ])
            subtotal_row["Denied"] = sum_money([
                product_denied,
                0 if customer_is_mckesson else processing_fee_amount
            ])
            subtotal_row["Price Variance"] = product_total_row.get(
                "Price Variance", ""
            )
            if "Total Approved vs Claimed" in subtotal_row:
                subtotal_row["Total Approved vs Claimed"] = ""

            insert_at = product_total_index + 1
            rows_to_insert = []
            if rounding_off_row is not None:
                rows_to_insert.append(rounding_off_row)
            if has_processing_fee:
                rows_to_insert.append(processing_fee_row)
            rows_to_insert.append(subtotal_row)
            df = pd.concat([
                df.iloc[:insert_at],
                pd.DataFrame(rows_to_insert),
                df.iloc[insert_at:]
            ], ignore_index=True)
            if "Total Approved vs Claimed" in df.columns:
                fee_rows = df["DESCRIPTION"].astype(str).str.strip().str.casefold().eq(
                    "processing fee"
                )
                df.loc[fee_rows, "Total Approved vs Claimed"] = ""
        else:
            df.loc[total_rows, "DESCRIPTION"] = "Total Approved Amount"
except Exception as e:
    print("Final total row recalculation failed:", e)
# Save dataframe starting from row 2 (leave row 1 for header)
try:
    contract_owner_comment = get_contract_pricing_comment(
        pricing_value,
        group_value
    )
    current_comments = df["Customer Comments"].fillna("").astype(str)
    contract_comment_mask = (
        df["__Contract Price Available"].fillna(False).astype(bool)
        & ~current_comments.str.contains("Denied", case=False, na=False)
        & ~current_comments.str.contains(
            "Customer pricing",
            case=False,
            na=False
        )
    )
    df.loc[contract_comment_mask, "Customer Comments"] = contract_owner_comment
    df.drop(columns=["__Contract Price Available"], inplace=True)
    print(
        "Contract pricing comment source:",
        repr(pricing_value),
        "→",
        contract_owner_comment
    )
    df.to_excel(excel_path, index=False, startrow=1)
except PermissionError:
    fallback_excel_path = os.path.join(
        EXCEL_DIR,
        f"{pdf_name}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    )
    print(f"Output file is locked: {excel_path}")
    print(f"Saving to: {fallback_excel_path}")
    excel_path = fallback_excel_path
    df.to_excel(excel_path, index=False, startrow=1)
wb = load_workbook(excel_path)
ws = wb.active
# HEADER VALUES (ROW 1)
ws["A1"] = pdf_name
ws["B1"] = customer_name
ws["C1"] = invoice_date
set_excel_date(ws["C1"], invoice_date)
# Date calculations
try:
  if invoice_date:
    inv_date_obj = datetime.strptime(invoice_date, "%m/%d/%Y")

    # If State exists, it is moved to column A,
    # so the date cells shift one column to the right.
    has_state = "State" in df.columns

    plus_180_cell = "X1" if has_state else "W1"
    minus_365_cell = "Y1" if has_state else "X1"

        # +180 days — Excel formula
    ws[plus_180_cell] = "=C1+180"
    ws[plus_180_cell].number_format = "mm/dd/yyyy"

    # -365 days — Excel formula
    ws[minus_365_cell] = "=C1-365"
    ws[minus_365_cell].number_format = "mm/dd/yyyy"
except Exception as e:
    print("Date calculation failed:", e)
# Store NDC/UPC identifiers as numbers, retaining leading zeroes in display.
ndc_upc_column = next(
    (
        cell.column
        for cell in ws[2]
        if str(cell.value).strip().upper() == "NDC/UPC"
    ),
    None
)
if ndc_upc_column is not None:
    for row_index in range(3, ws.max_row + 1):
        cell = ws.cell(row=row_index, column=ndc_upc_column)
        raw_value = str(cell.value).strip() if cell.value is not None else ""
        if re.fullmatch(r"\d{5}-\d{3}-\d{2}", raw_value):
            digits = raw_value.replace("-", "")
            number_format = "00000-000-00"
        elif re.fullmatch(r"\d{10,13}", raw_value):
            digits = raw_value
            number_format = "0" * len(digits)
        else:
            continue
        cell.value = int(digits)
        cell.number_format = number_format

# Keep populated expiry-date fields as Excel dates users can inspect/edit.
for header_cell in ws[2]:
    if str(header_cell.value).strip().upper() not in {
        "EXP.DATE",
        "SAP EXPIRY DATE"
    }:
        continue
    for row_index in range(3, ws.max_row + 1):
        cell = ws.cell(row=row_index, column=header_cell.column)
        if cell.value is not None and str(cell.value).strip():
            set_excel_date(cell, cell.value)

# Keep Excel calculation enabled when opening the workbook.
wb.calculation.calcMode = "auto"
wb.calculation.fullCalcOnLoad = True
wb.calculation.forceFullCalc = True
ws.sheet_view.showFormulas = False
# HEADER STYLE (NOW ROW 2 because row 1 is metadata)
header_fill = PatternFill(start_color="D9EAF7", end_color="D9EAF7", fill_type="solid")
header_font = Font(bold=True, color="000000")
plain_header_font = Font(bold=True, color="000000")
header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

thin_border = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin")
    )
# Apply style to ACTUAL table header (row 2 now)
extended_cost_column = next(
    (cell.column for cell in ws[2]
     if str(cell.value).strip().upper() == "EXTENDED COST"),
    None
)
for cell in ws[2]:
    if extended_cost_column is not None and cell.column <= extended_cost_column:
        cell.fill = PatternFill(fill_type=None)
        cell.font = plain_header_font
    else:
        cell.fill = header_fill
        cell.font = header_font
    cell.alignment = header_align
    cell.border = thin_border
    if cell.value:
        ws.column_dimensions[cell.column_letter].width = min(max(len(str(cell.value)) + 2, 12), 20)
    ws.row_dimensions[2].height = 60
sap_ndc_column = next(
    (
        cell.column
        for cell in ws[2]
        if str(cell.value).strip().upper() == "SAP NDC"
    ),
    None
)
if sap_ndc_column is not None:
    pink_fill = PatternFill(
        start_color="F4CCCC",
        end_color="F4CCCC",
        fill_type="solid"
    )
    for row in ws.iter_rows(
        min_row=1,
        max_row=2,
        min_col=sap_ndc_column,
        max_col=ws.max_column
    ):
        for cell in row:
            cell.fill = pink_fill
data_align = Alignment(horizontal="left", vertical="center")
data_align = Alignment(horizontal="left", vertical="center", wrap_text=False)
for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
    if row[0].row == 2:
        continue
    for cell in row:
        cell.alignment = data_align
for row_index in range(1, ws.max_row + 1):
    if row_index != 2:
        ws.row_dimensions[row_index].height = None
unit_price_column = next(
    (cell.column for cell in ws[2]
     if str(cell.value).strip() == "Unit Price approved by Lifestar"),
    None
)
if unit_price_column is not None:
    unit_price_letter = ws.cell(row=2, column=unit_price_column).column_letter
    ws.column_dimensions[unit_price_letter].width = 20
    for row in ws.iter_rows(
        min_row=2,
        max_row=ws.max_row,
        min_col=unit_price_column,
        max_col=unit_price_column
    ):
        cell = row[0]
        cell.alignment = Alignment(
            horizontal="center" if cell.row == 2 else "left",
            vertical="center",
            wrap_text=True
        )
currency_headers = {
    "UNIT COST",
    "UNIT_PRICE",
    "EXTENDED COST",
    "EXTENDED_PRICE",
    "CONTRACT PRICE",
    "STANDARD PRICE",
    "AMOUNT APPROVED BY LIVESTAR",
    "UNIT PRICE APPROVED BY LIVESTAR",
    "DENIED",
    "PRICE VARIANCE",
    "LIFESTAR VS CUSTOMER",
    "TOTAL APPROVED VS CLAIMED"
}
for header_cell in ws[2]:
    if str(header_cell.value).strip().upper() not in currency_headers:
        continue
    for row in ws.iter_rows(
        min_row=3,
        max_row=ws.max_row,
        min_col=header_cell.column,
        max_col=header_cell.column
    ):
        cell = row[0]
        if isinstance(cell.value, str):
            cleaned_value = cell.value.strip().replace("$", "").replace(",", "")
            numeric_value = pd.to_numeric(cleaned_value, errors="coerce")
            if not pd.isna(numeric_value):
                cell.value = float(numeric_value)
        if isinstance(cell.value, (int, float)):
            cell.number_format = '$#,##0.00;-$#,##0.00'
# Force the two approved pricing columns to display trailing zeroes.
for header_cell in ws[2]:
    if str(header_cell.value).strip() not in {
        "Unit Price approved by Lifestar",
        "Amount approved by Lifestar",
        "Lifestar vs Customer",
        "Total Approved vs Claimed"
    }:
        continue
    for row in ws.iter_rows(
        min_row=3,
        max_row=ws.max_row,
        min_col=header_cell.column,
        max_col=header_cell.column
    ):
        cell = row[0]
        numeric_value = pd.to_numeric(cell.value, errors="coerce")
        if not pd.isna(numeric_value):
            cell.value = round_money(numeric_value)
            cell.number_format = '$#,##0.00;-$#,##0.00'
# Display the approved regular-Rx quantity as a count, not currency.
quantity_summary_column = next(
    (
        cell.column for cell in ws[2]
        if str(cell.value).strip().casefold() == "quantity"
    ),
    None
)
denied_summary_column = next(
    (
        cell.column for cell in ws[2]
        if str(cell.value).strip().casefold() == "denied"
    ),
    None
)
if quantity_summary_column is not None and denied_summary_column is not None:
    for row_index in range(3, ws.max_row + 1):
        quantity_label = str(
            ws.cell(row=row_index, column=quantity_summary_column).value
        ).strip().casefold()
        if "total rx regular pieces processed" in quantity_label:
            ws.cell(
                row=row_index,
                column=denied_summary_column
            ).number_format = "0.####"
for row in ws.iter_rows():
    for cell in row:
        cell_font = copy(cell.font)
        cell_font.name = "Calibri"
        cell_font.sz = 9
        cell.font = cell_font
description_column = next(
    (
        cell.column
        for cell in ws[2]
        if str(cell.value).strip().upper() == "DESCRIPTION"
    ),
    None
)
if description_column is not None:
    total_approved_col = next(
        (
            cell.column
            for cell in ws[2]
            if str(cell.value).strip().upper() == "TOTAL APPROVED VS CLAIMED"
        ),
        None
    )
    for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
        if str(row[description_column - 1].value).strip().upper() not in {
            "PRODUCT TOTAL",
            "TOTAL",
            "SUB-TOTAL",
            "TOTAL APPROVED AMOUNT"
        }:
            continue
        for cell in row:
            if cell.value is None or str(cell.value).strip() == "":
                continue
            if total_approved_col is not None and cell.column == total_approved_col:
                cell.value = ""
                cell.border = Border()
                continue
            cell_font = copy(cell.font)
            cell_font.name = "Calibri"
            cell_font.sz = 11
            cell_font.bold = True
            cell.font = cell_font
            if cell.column == description_column:
                continue
            cell_border = copy(cell.border)
            cell_border.top = Side(style="thin", color="000000")
            cell_border.bottom = Side(style="double", color="000000")
            cell.border = cell_border
if description_column is not None:
    for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
        if str(row[description_column - 1].value).strip().casefold() != "processing fee":
            continue
        for cell in row:
            if cell.value is None or str(cell.value).strip() == "":
                continue
            cell_font = copy(cell.font)
            cell_font.bold = True
            cell_font.color = "000000"
            cell_font.sz = 11
            cell.font = cell_font
            cell_border = copy(cell.border)
            cell_border.bottom = Side()
            cell.border = cell_border
    for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
        if str(row[description_column - 1].value).strip().casefold() != "rounding off":
            continue
        for cell in row:
            if cell.value is None or str(cell.value).strip() == "":
                continue
            cell_font = copy(cell.font)
            cell_font.name = "Calibri"
            cell_font.sz = 11
            cell_font.bold = True
            cell.font = cell_font
a1_font = copy(ws["A1"].font)
for cell in ws[1]:
    cell_font = copy(cell.font)
    cell_font.bold = True
    cell.font = cell_font
    cell_alignment = copy(cell.alignment)
    cell_alignment.horizontal = "center"
    cell_alignment.vertical = "center"
    cell.alignment = cell_alignment
for column_cells in ws.columns:
    column_letter = column_cells[0].column_letter
    max_content_length = max(
        (
            len(str(cell.value).replace("\n", " "))
            for cell in column_cells
            if cell.value is not None
        ),
        default=0
    )
    ws.column_dimensions[column_letter].width = min(
        max(max_content_length + 2, 12),
        255
    )
for cell in ws[2]:
    cell_alignment = copy(cell.alignment)
    cell_alignment.wrap_text = True
    cell_alignment.horizontal = "center"
    cell_alignment.vertical = "center"
    cell.alignment = cell_alignment
    if str(cell.value).strip() in {
        "Unit Price approved by Lifestar",
        "6 Months Expiry Check (this should be positive)",
        "12 months Expiry Check (this should be negative)"
    }:
        ws.column_dimensions[cell.column_letter].width = 20
for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
    if not any(
        "denied" in str(cell.value).casefold()
        for cell in row
        if cell.value is not None
    ):
        continue
    for cell in row:
        if cell.value is None or str(cell.value).strip() == "":
            continue
        cell_font = copy(cell.font)
        cell_font.color = "FFFF0000"
        cell.font = cell_font
# Preserve the calculated fields as live Excel formulas on item and total rows.
header_columns = {
    str(cell.value).strip(): cell.column
    for cell in ws[2]
    if cell.value is not None
}
column_letters = {
    header: ws.cell(row=2, column=column).column_letter
    for header, column in header_columns.items()
}
description_column = header_columns.get("DESCRIPTION")
ndc_column = header_columns.get("NDC/UPC")
product_excel_rows = []
total_excel_rows = []
subtotal_excel_rows = []
for row_index in range(3, ws.max_row + 1):
    description = (
        str(ws.cell(row=row_index, column=description_column).value or "")
        .strip()
        .upper()
        if description_column is not None
        else ""
    )
    if description == "TOTAL":
        total_excel_rows.append(row_index)
    elif description in {"SUB-TOTAL", "TOTAL APPROVED AMOUNT"}:
        subtotal_excel_rows.append(row_index)
    if ndc_column is None:
        continue
    ndc_value = ws.cell(row=row_index, column=ndc_column).value
    ndc_digits = re.sub(r"\D", "", str(ndc_value or ""))
    if len(ndc_digits) in {10, 11, 12, 13}:
        product_excel_rows.append(row_index)

def excel_cell(header, row_index):
    column_letter = column_letters.get(header)
    return f"{column_letter}{row_index}" if column_letter else None

for row_index in product_excel_rows:
    quantity_cell = excel_cell("Quantity", row_index)
    qty_cell = excel_cell("QTY", row_index)
    fpe_cell = excel_cell("F/P/E", row_index)
    dosage_cell = excel_cell("Dosage", row_index)
    partial_cell = excel_cell("PARTIAL", row_index)
    if quantity_cell and qty_cell and fpe_cell:
        fpe_value = str(ws[fpe_cell].value or "").strip().upper()
        quantity_formula = None
        if fpe_value == "E" and dosage_cell:
            quantity_formula = (
                f'=ROUND({qty_cell}/{dosage_cell},4)'
            )
        elif fpe_value == "P":
            partial_value = partial_cell if partial_cell else '""'
            quantity_formula = (
                f'=ROUND({partial_cell}*{qty_cell},4)'
            )
        elif fpe_value == "F":
            quantity_formula = f'=ROUND({qty_cell},4)'
        if quantity_formula is not None:
            ws[quantity_cell] = quantity_formula
        ws[quantity_cell].number_format = "0.0000"

    unit_price_cell = excel_cell("Unit Price approved by Lifestar", row_index)
    approved_amount_cell = excel_cell("Amount approved by Lifestar", row_index)
    denied_cell = excel_cell("Denied", row_index)
    variance_cell = excel_cell("Price Variance", row_index)
    claimed_header = (
        "EXTENDED COST"
        if "EXTENDED COST" in header_columns
        else "EXTENDED_PRICE"
    )
    claimed_cell = excel_cell(claimed_header, row_index)
    if unit_price_cell and quantity_cell and approved_amount_cell:
        ws[approved_amount_cell] = (
            f'=ROUND({unit_price_cell}*{quantity_cell},2)'
        )
    if unit_price_cell and denied_cell:
        claimed_value = claimed_cell if claimed_cell else '""'
        ws[denied_cell] = (
            f'=IF({unit_price_cell}=0,{claimed_value},0)'
        )
    if unit_price_cell and variance_cell and approved_amount_cell and denied_cell:
        unit_cost_cells = [
            excel_cell(header, row_index)
            for header in ("UNIT COST", "UNIT_PRICE")
            if header in header_columns
        ]
        if len(unit_cost_cells) > 1:
            unit_cost_cell = (
                f'IF({unit_cost_cells[0]}<>"",'
                f'{unit_cost_cells[0]},{unit_cost_cells[1]})'
            )
        elif unit_cost_cells:
            unit_cost_cell = unit_cost_cells[0]
        else:
            unit_cost_cell = "0"
        claimed_value = claimed_cell if claimed_cell else "0"
        ws[variance_cell] = (
           f'=IF({unit_price_cell}={unit_cost_cell},0,'
    f'IF({denied_cell}=0,'
    f'({claimed_value}-{approved_amount_cell}),(0)))'
        )


 # Lifestar vs Customer = Unit Price approved by Lifestar - Unit Cost
    lifestar_vs_customer_cell = excel_cell(
        "Lifestar vs Customer", row_index
    )
    if lifestar_vs_customer_cell and unit_price_cell and unit_cost_cell:
        ws[lifestar_vs_customer_cell] = (
            f'=ROUND({unit_price_cell}-{unit_cost_cell},2)'
        )
   # Total Approved vs Claimed
    total_approved_vs_claimed_cell = excel_cell(
        "Total Approved vs Claimed", row_index
    )

    if (
        total_approved_vs_claimed_cell
        and approved_amount_cell
        and claimed_cell
    ):
        ws[total_approved_vs_claimed_cell] = (
            f'=ROUND({approved_amount_cell}-{claimed_cell},2)'
        )
    # Concatenate = SAP NDC + LOT#
    concatenate_cell = excel_cell("Concatenate", row_index)
    sap_ndc_cell = excel_cell("SAP NDC", row_index)
    lot_cell = excel_cell("LOT#", row_index)

    if concatenate_cell and sap_ndc_cell and lot_cell:
        ws[concatenate_cell] = (
            f'=CONCATENATE({sap_ndc_cell},{lot_cell})'
        )
    date_check_cell = excel_cell("Date Check", row_index)
    sap_expiry_cell = excel_cell("SAP Expiry Date", row_index)
    pdf_expiry_cell = excel_cell("EXP.DATE", row_index)
    if date_check_cell and sap_expiry_cell and pdf_expiry_cell:
        ws[date_check_cell] = (
            f'={sap_expiry_cell}={pdf_expiry_cell}'
        )
    six_month_cell = excel_cell(
        "6 Months Expiry Check (this should be positive)", row_index
    )
    twelve_month_cell = excel_cell(
        "12 months Expiry Check (this should be negative)", row_index
    )

    # Expiry checks
    six_month_cell = excel_cell(
        "6 Months Expiry Check (this should be positive)", row_index
    )
    twelve_month_cell = excel_cell(
        "12 months Expiry Check (this should be negative)", row_index
    )

    has_state = "State" in df.columns

    plus_180_cell = "X1" if has_state else "W1"
    minus_365_cell = "Y1" if has_state else "X1"

    sap_expiry_value = (
        str(ws[sap_expiry_cell].value or "").strip().upper()
        if sap_expiry_cell
        else ""
    )
    if sap_expiry_value in {"", "#N/A", "#N/A"}:
        if six_month_cell:
            ws[six_month_cell] = "#N/A"
        if twelve_month_cell:
            ws[twelve_month_cell] = "#N/A"
    else:
        if six_month_cell and sap_expiry_cell:
            ws[six_month_cell] = (
            f'=${plus_180_cell[0]}$1-{sap_expiry_cell}'
            )

        if twelve_month_cell and sap_expiry_cell:
            ws[twelve_month_cell] = (
            f'=${minus_365_cell[0]}$1-{sap_expiry_cell}'
            )
def sum_formula_for_rows(column_letter, row_indices):
    if not row_indices:
        return "=0"
    ranges = []
    first = previous = row_indices[0]
    for row_index in row_indices[1:]:
        if row_index == previous + 1:
            previous = row_index
            continue
        ranges.append(
            f"{column_letter}{first}:{column_letter}{previous}"
            if first != previous else f"{column_letter}{first}"
        )
        first = previous = row_index
    ranges.append(
        f"{column_letter}{first}:{column_letter}{previous}"
        if first != previous else f"{column_letter}{first}"
    )
    return f"=SUM({','.join(ranges)})"

for row_index in total_excel_rows:
    for header in (
        "Quantity",
        "Amount approved by Lifestar",
        "Denied",
        "Price Variance"
    ):
        column_letter = column_letters.get(header)
        if column_letter:
            ws[f"{column_letter}{row_index}"] = sum_formula_for_rows(
                column_letter, product_excel_rows
            )
for row_index in subtotal_excel_rows:
    for header in (
        "Quantity",
        "Amount approved by Lifestar",
        "Denied",
        "Price Variance"
    ):
        column_letter = column_letters.get(header)
        if not column_letter:
            continue
        if header == "Quantity" and total_excel_rows:
            ws[f"{column_letter}{row_index}"] = (
                f"={column_letter}{total_excel_rows[0]}"
            )
            continue
        component_rows = [
            candidate
            for candidate in range(3, row_index)
            if candidate in total_excel_rows
            or str(
                ws.cell(row=candidate, column=description_column).value or ""
            ).strip().casefold() in {"processing fee", "rounding off"}
        ] if description_column is not None else []
        if component_rows:
            ws[f"{column_letter}{row_index}"] = sum_formula_for_rows(
                column_letter, component_rows
            )
# Keep the NDC visibly marked on denied rows after all other cell formatting.
for row_index in range(3, ws.max_row + 1):
    row_is_denied = any(
        "denied" in str(cell.value).casefold()
        for cell in ws[row_index]
        if cell.value is not None
    )
    if row_is_denied and ndc_column is not None:
        ndc_cell = ws.cell(row=row_index, column=ndc_column)
        ndc_font = copy(ndc_cell.font)
        ndc_font.color = "FFFF0000"
        ndc_cell.font = ndc_font
# Mark missing lookup/check data on product rows without replacing populated values.
missing_data_headers = {
    "SAP EXPIRY DATE",
    "DATE CHECK",
    "6 MONTHS EXPIRY CHECK (THIS SHOULD BE POSITIVE)",
    "12 MONTHS EXPIRY CHECK (THIS SHOULD BE NEGATIVE)",
    "GENERAL SALES VERIFICATION",
    "CENCORA SALES VERIFICATION",
    "OTB SALES",
    "OTB SALES FOR THIS ROWS"
}
missing_data_columns = [
    column
    for header, column in header_columns.items()
    if header.strip().upper() in missing_data_headers
]
for row_index in product_excel_rows:
    for column in missing_data_columns:
        cell = ws.cell(row=row_index, column=column)
        if cell.value is None or not str(cell.value).strip():
            cell.value = "#N/A"
# Highlight #N/A in the requested expiry fields, including formula results.
expiry_check_headers = {
    "SAP EXPIRY DATE",
    "DATE CHECK",
    "6 MONTHS EXPIRY CHECK (THIS SHOULD BE POSITIVE)",
    "12 MONTHS EXPIRY CHECK (THIS SHOULD BE NEGATIVE)"
}
for header, column in header_columns.items():
    if header.strip().upper() not in expiry_check_headers:
        continue
    column_letter = ws.cell(row=2, column=column).column_letter
    if ws.max_row >= 3:
        ws.conditional_formatting.add(
            f"{column_letter}3:{column_letter}{ws.max_row}",
            FormulaRule(
                formula=[f'{column_letter}3="#N/A"'],
                font=Font(color="FFFF0000")
            )
        )
    for row_index in product_excel_rows:
        cell = ws.cell(row=row_index, column=column)
        if str(cell.value or "").strip().upper() == "#N/A":
            cell_font = copy(cell.font)
            cell_font.color = "FFFF0000"
            cell.font = cell_font
wb.save(excel_path)
print(f"Saved with metadata header: {excel_path}")