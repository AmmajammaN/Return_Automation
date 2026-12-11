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
    for column_name in ("UNIT_PRICE", "UNIT COST", "Price"):
        column = next(
            (
                existing_column for existing_column in frame.columns
                if str(existing_column).strip().casefold()
                == column_name.casefold()
            ),
            None
        )
        if column is not None:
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

def filter_contract_rows_by_invoice_date(contract_rows, invoice_date):
    invoice_date_obj = parse_date_value(invoice_date)
    if pd.isna(invoice_date_obj):
        print("Invoice date is unavailable; no contract rows can be date-matched")
        return contract_rows.iloc[0:0].copy()

    return contract_rows.loc[
        contract_rows["Start Date"].le(invoice_date_obj)
        & contract_rows["End Date"].ge(invoice_date_obj)
    ].copy()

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
pdf_files = [
    file for file in os.listdir(PDF_DIR)
    if not file.startswith("~$") and file.lower().endswith(".pdf")
]
if not pdf_files:
    raise FileNotFoundError(
        f"No PDF files found in the configured input folder: {PDF_DIR}"
    )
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
        if prefix is None:
            return {}

        prefix = str(prefix).strip().upper()

        if not prefix or prefix in ("NAN", "NONE"):
            return {}

        # Normalize prefixes in the Excel sheet
        available_prefixes = (
            prefix_df["Prefix"]
            .fillna("")
            .astype(str)
            .str.strip()
            .str.upper()
        )

        # Try the most specific configured prefix first, then fall back to
        # shorter prefixes so 2-letter and 3-letter groups are also resolved.
        prefix_lengths = [5, 4, 3, 2]

        for length in prefix_lengths:
            if len(prefix) < length:
                continue

            current_prefix = prefix[:length]
            match = prefix_df[available_prefixes == current_prefix]

            if not match.empty:
                row = match.iloc[0]

                result = {
                    "Group": str(row.get("Group", "")).strip()
                    if row.get("Group") is not None else "",
                    "Pricing": str(row.get("Pricing", "")).strip()
                    if row.get("Pricing") is not None else "",
                    "Type of Customer": str(
                        row.get("Type of Customer", "")
                    ).strip()
                    if row.get("Type of Customer") is not None else ""
                }

                print(f"Matched Prefix: {current_prefix}")
                print(f"Group: {result['Group']}")
                print(f"Pricing: {result['Pricing']}")
                print(f"Customer Type: {result['Type of Customer']}")

                return result

        # Preserve VAR special handling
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
    direct_invoice_pricing = re.search(
        r"\bDIRECT\s+INVOICE\b",
        pricing_line,
        re.IGNORECASE
    )
    mode_match = re.search(
        r"\b(INDIRECT|DIRECT)\b",
        pricing_line,
        re.IGNORECASE
    )
    mop = (
        "D"
        if direct_invoice_pricing
        else mode_match.group(1)[0].upper()
        if mode_match
        else ""
    )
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
        if owner_key == "TBC":
            owner_key = "THEBUYERSCONSORTIUM"
    else:
        owner_word = re.match(r"[A-Z0-9]+", pricing_line, re.IGNORECASE)
        owner_key = (
            re.sub(r"[^A-Z0-9]", "", owner_word.group(0).upper())
            if owner_word
            else ""
        )
    return owner_key, mop

def normalize_contract_mop(value):
    mop_text = re.sub(r"[^A-Z]", "", str(value).upper())
    if mop_text == "I" or "INDIRECT" in mop_text:
        return "I"
    if mop_text == "D" or "DIRECT" in mop_text:
        return "D"
    return ""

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
        r"\bInvoice\s*Date\s*[:\-]?\s*(\d{1,2}[/-]\d{1,2}[/-]\d{4})",
        r"\bDebit\s*Date\s*[:\-]?\s*(\d{1,2}[/-]\d{1,2}[/-]\d{4})",
        r"\bCreated\s*:\s*(\d{1,2}[/-]\d{1,2}[/-]\d{4})",
        r"\bDate\s*[:\-]\s*(\d{1,2}[/-]\d{1,2}[/-]\d{4})"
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
product_mop_column = next(
    (
        column
        for column in lookup_df.columns
        if re.sub(r"[^A-Z0-9]", "", str(column).upper())
        in {"MOP", "PRODUCTMOP"}
    ),
    None
)
lookup_df.rename(columns={
    "Contract Owner Name": "Owner Name",
    "Contract Product Price": "Price"
}, inplace=True)
if product_mop_column is not None:
    lookup_df.rename(columns={product_mop_column: "MOP"}, inplace=True)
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
for file in pdf_files:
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
            lookup_df["Owner Name"].apply(normalize_text).str.contains(
                group_clean,
                na=False,
                regex=False
            )
        ].copy()
        if filtered_lookup_df.empty:
            print("No contract rows matched the configured owner")
        if "MOP" in filtered_lookup_df.columns:
            _, configured_mop = get_contract_owner_and_mop(
                pricing_value,
                group_value
            )
            if configured_mop:
                filtered_lookup_df = filtered_lookup_df.loc[
                    filtered_lookup_df["MOP"].map(
                        normalize_contract_mop
                    ).eq(configured_mop)
                ].copy()
        elif get_contract_owner_and_mop(pricing_value, group_value)[1]:
            print("Contract lookup is missing Product MOP")
            filtered_lookup_df = lookup_df.iloc[0:0].copy()
        if filtered_lookup_df.empty:
            print("No contract rows matched the configured owner and MOP")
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
            "amerisourcebergen",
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
    "PUBLIX": {
        "keywords": ["publix"],
        "sales_df": sales_df,
        "sales_column": "Publix Sales Verification",
        "owner_suffix": "PUBLIX",
        "mop": "D"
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

def lookup_standard_price(value, price_map):
    ndc = normalize_ndc(value)
    if not ndc:
        return None
    if ndc in price_map:
        return price_map[ndc]

    possible_keys = set()
    if len(ndc) == 11:
        for zero_position in (4, 5, 8):
            if ndc[zero_position] == "0":
                possible_keys.add(
                    ndc[:zero_position] + ndc[zero_position + 1:]
                )
    elif len(ndc) == 10:
        possible_keys.update(
            ndc[:zero_position] + "0" + ndc[zero_position:]
            for zero_position in (4, 5, 8)
        )
    matching_prices = {
        price_map[key]
        for key in possible_keys
        if key in price_map
    }
    if len(matching_prices) == 1:
        return matching_prices.pop()
    return None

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
    normalized_text = re.sub(r"[^a-z0-9]+", " ", t)
    if all(
        label in normalized_text
        for label in ("units in pkg", "full qty", "partial qty", "lot")
    ):
        return "PACKINGSLIP"
    if re.search(
        r"\b(?:GA|VA)\s*-\s*\d{10,11}\b"
        r".{0,500}?\$\s*[\d,]+\.\d{2}\s+\$\s*[\d,]+\.\d{2}",
        text,
        re.I | re.S
    ):
        return "PHARMALINK"
    if "inmar" in t:
        return "INMAR"
    if "pharma logistics" in t or "pharmalogistics" in t:
        return "PHARMALOGISTICS"
    if re.search(r"\d{10,11}.*\$\d+\.\d+\s+\$\d+\.\d+", text, re.S):
        return "PHARMALINK"
    return "UNKNOWN"
def extract_customer_name(text):
    text = text.upper()
    if "CENCORA" in text or "AMERISOURCEBERGEN" in text or "AMERISOURCE" in text:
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
PL2_ROW_END = re.compile(
    r"\$\d[\d,]*\.\d+\s+\$\d[\d,]*\.\d+$"
)
NDC_IDENTIFIER = (
    r"(?:\d{10,11}|\d{5}-\d{3}-\d{2}|"
    r"(?=[A-Z0-9]{10,13}(?![A-Z0-9]))"
    r"(?=[A-Z0-9]*[A-Z])(?=[A-Z0-9]*\d)[A-Z0-9]+)"
)
NDC_PRODUCT_PATTERN = (
    r"^(?:(?:GA|VA)\s*-\s*)?"
    r"(?:\d{10,11}|\d{5}-\d{3}-\d{2}|"
    r"(?=[A-Z0-9]{10,13}$)(?=[A-Z0-9]*[A-Z])"
    r"(?=[A-Z0-9]*\d)[A-Z0-9]+)$"
)
PL2_ROW_PATTERN = re.compile(
    rf"^\s*(?P<ndc>{NDC_IDENTIFIER})(?![A-Z0-9])\s*"
    r"(?P<body>.*?)\s+"
    r"\$(?P<unit>\d[\d,]*\.\d+)\s+"
    r"\$(?P<extended>\d[\d,]*\.\d+)$",
    re.S | re.IGNORECASE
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


def _pharmalink_descriptions_from_columns(page):
    words = page.extract_words(x_tolerance=2, y_tolerance=3)
    description_header = next(
        (word for word in words if word["text"].casefold() == "description"),
        None
    )
    control_header = next(
        (word for word in words if word["text"].casefold() == "ctrl"),
        None
    )
    expiry_header = next(
        (word for word in words if word["text"].casefold() == "exp"),
        None
    )
    if not description_header or not control_header or not expiry_header:
        return []

    expiry_words = sorted(
        {
            round(word["top"], 2)
            for word in words
            if expiry_header["x0"] - 12 <= word["x0"] <= expiry_header["x1"] + 20
            and re.fullmatch(r"\d{1,2}/\d{4}", word["text"])
        }
    )
    ordered_words = sorted(words, key=lambda word: (word["top"], word["x0"]))
    descriptions = []
    for index, top in enumerate(expiry_words):
        next_top = (
            expiry_words[index + 1]
            if index + 1 < len(expiry_words)
            else top + 10
        )
        description_end = min(next_top - 1, top + 10)
        description_words = [
            word["text"]
            for word in ordered_words
            if description_header["x0"] - 4 <= word["x0"] < control_header["x0"] - 2
            and top - 1 <= word["top"] < description_end
        ]
        descriptions.append(" ".join(description_words).strip())
    return descriptions


def parse_pharmalink_v2(pdf_path):
    rows, buffer = [], ""
    buffer_prefix = ""
    pending_prefix = ""
    pending_marker_details = ""

    with pdfplumber.open(pdf_path) as pdf:
        for page_number, page in enumerate(pdf.pages, start=1):
            text = page.extract_text()
            last_description_row_index = None
            can_append_description = False
            page_row_start = len(rows)

            if not text:
                print(
                    f"[PDF DEBUG] {os.path.basename(pdf_path)} "
                    f"page {page_number}: no extractable text"
                )
                continue

            print(
                f"\n[PDF DEBUG] Raw PharmaLink text "
                f"({os.path.basename(pdf_path)}, page {page_number}):"
            )
            print(text)

            for line in text.split("\n"):
                line = line.strip()

                if not line:
                    continue

                # Detect GA - or VA - even when NDC is on the same line
                marker_match = re.match(
                           r"^\s*([A-Za-z]+)\s*-\s*(.*)$",
                            line,
                            re.IGNORECASE
                        )
                line_prefix = ""

                if marker_match:
                    line_prefix = f"{marker_match.group(1).upper()} -"
                    line = marker_match.group(2).strip()

                    # Preserve the prefix for the next NDC row
                    pending_prefix = line_prefix
                    pending_marker_details = ""

                    # If marker has no remaining content, wait for NDC
                    if not line:
                        continue

                # A pending marker identifies the next token as the NDC,
                # including NDC identifiers containing letters.
                ndc_match = re.match(
                    rf"(?P<ndc>{NDC_IDENTIFIER})(?![A-Z0-9])",
                    line,
                    re.IGNORECASE
                ) if pending_prefix else None
                if ndc_match is None:
                    ndc_match = re.search(r"\b\d{10,11}\b", line)
                if ndc_match is None:
                    ndc_match = re.search(
                        rf"(?<![A-Z0-9]){NDC_IDENTIFIER}(?![A-Z0-9])",
                        line,
                        re.IGNORECASE
                    )

                if ndc_match:
                    # Finish the previous row first
                    if buffer:
                        print(
                            f"[PDF DEBUG] Finalizing prior buffer: {buffer}"
                        )
                        process_buffer(
                            buffer, rows, buffer_prefix
                        )

                    # Use prefix from current line or pending marker
                    buffer_prefix = line_prefix or pending_prefix
                    pending_prefix = ""

                    ndc = ndc_match.group(0)
                    ndc_tail = line[ndc_match.end():].strip()
                    if pending_marker_details:
                        detail_expiry = re.search(
                            r"(?<!\S)(\d{1,2}/\d{4}|\d{1,2}/\d{1,2}/\d{4})(?!\S)",
                            pending_marker_details
                        )
                        if detail_expiry and ndc_tail:
                            before_expiry = pending_marker_details[
                                :detail_expiry.start()
                            ].rstrip()
                            lot_separator = before_expiry.rfind(" ")
                            if lot_separator >= 0:
                                pending_marker_details = (
                                    before_expiry[:lot_separator]
                                    + " "
                                    + ndc_tail
                                    + before_expiry[lot_separator:]
                                    + " "
                                    + pending_marker_details[detail_expiry.start():]
                                )
                        buffer = f"{ndc} {pending_marker_details}".strip()
                        pending_marker_details = ""
                    else:
                        buffer = line[ndc_match.start():].strip()

                    print(
                        f"[PDF DEBUG] NDC found: {ndc_match.group(0)}; "
                        f"row buffer starts as: {buffer}; "
                        f"preserved prefix: {buffer_prefix!r}"
                    )

                else:
                    # Append continuation text to current row
                    if buffer:
                        buffer += " " + line
                        can_append_description = False
                    elif pending_prefix and line_prefix:
                        pending_marker_details = line
                        can_append_description = False
                    elif pending_marker_details:
                        pending_marker_details += " " + line
                        can_append_description = False
                    elif can_append_description and last_description_row_index is not None:
                        description_continuation = re.fullmatch(
                            r"[A-Z][A-Z0-9'/%-]*(?:\s+[A-Z][A-Z0-9'/%-]*)*",
                            line
                        )
                        if (
                            description_continuation
                            and not re.fullmatch(
                                r"(?:TOTAL|SUB[ -]?TOTAL|PAGE(?:\s+\d+)?)",
                                line,
                                re.IGNORECASE
                            )
                        ):
                            previous_description = rows[
                                last_description_row_index
                            ].get("DESCRIPTION", "").strip()
                            rows[last_description_row_index]["DESCRIPTION"] = (
                                f"{previous_description} {line}".strip()
                            )
                        else:
                            can_append_description = False
                    else:
                        can_append_description = False

                # Finalize a complete row
                if buffer and PL2_ROW_END.search(buffer):
                    print(
                        f"[PDF DEBUG] Price-ending row buffer: {buffer}"
                    )
                    rows_before_emit = len(rows)
                    process_buffer(
                        buffer, rows, buffer_prefix
                    )
                    if len(rows) > rows_before_emit:
                        last_description_row_index = len(rows) - 1
                        can_append_description = True
                    buffer = ""
                    buffer_prefix = ""

            if buffer:
                print(
                    f"[PDF DEBUG] Buffer remains at end of page "
                    f"{page_number}: {buffer}"
                )

            page_rows = rows[page_row_start:]
            column_descriptions = _pharmalink_descriptions_from_columns(page)
            if len(column_descriptions) == len(page_rows):
                for row, description in zip(page_rows, column_descriptions):
                    if description:
                        row["DESCRIPTION"] = description
            elif column_descriptions:
                print(
                    f"[PDF DEBUG] Could not align PharmaLink description "
                    f"columns on page {page_number}: found "
                    f"{len(column_descriptions)} description rows for "
                    f"{len(page_rows)} parsed rows"
                )

    if buffer:
        print(f"[PDF DEBUG] Processing final buffer: {buffer}")
        process_buffer(buffer, rows, buffer_prefix)

    print(f"[PDF DEBUG] PharmaLink rows returned: {len(rows)}")

    for row_number, row in enumerate(rows, start=1):
        print(
            f"[PDF DEBUG] Parsed PharmaLink row "
            f"{row_number}: {row}"
        )

    return rows

def process_buffer(buffer, rows, ndc_prefix=""):
    m = PL2_ROW_PATTERN.search(buffer)
    if not m:
        print(f"[PDF DEBUG] Buffer did not match row pattern: {buffer}")
        return
    body = m.group("body").strip()
    body = re.sub(r"\s+", " ", body)
    body = re.sub(r"-\s+", "-", body)

    expiry_match = re.search(
        r"(?<!\S)(\d{1,2}/\d{4}|\d{1,2}/\d{1,2}/\d{4})(?!\S)",
        body
    )
    if expiry_match:
        before_expiry = body[:expiry_match.start()].rstrip()
        lot_match = re.search(r"(\S+)$", before_expiry)
        if lot_match:
            description = before_expiry[:lot_match.start()].strip()
            lot = lot_match.group(1)
            exp = expiry_match.group(1)
            trailing_values = [
                token for token in body[expiry_match.end():].split()
                if re.fullmatch(r"\d+(?:\.\d+)?", token)
            ]
            pkg_size = trailing_values[0] if trailing_values else ""
            units_per_pkg = trailing_values[1] if len(trailing_values) > 1 else ""
            quantity_values = trailing_values[2:]
            qty = ""
            partial = ""

            if len(quantity_values) >= 2:
                qty, partial = quantity_values[-2:]
            elif quantity_values:
                value = quantity_values[0]
                try:
                    unit_price = float(m.group("unit").replace(",", ""))
                    extended_price = float(
                        m.group("extended").replace(",", "")
                    )
                    package_units = float(pkg_size)
                    units = float(units_per_pkg)
                    if unit_price > 0 and package_units > 0 and units > 0:
                        extended_quantity = extended_price / unit_price
                        full_error = abs(extended_quantity - float(value))
                        partial_error = abs(
                            extended_quantity * package_units / units
                            - float(value)
                        )
                        if partial_error < full_error:
                            partial = value
                        else:
                            qty = value
                    else:
                        qty = value
                except (TypeError, ValueError, ZeroDivisionError):
                    qty = value

            rows.append({
                "NDC/UPC": m.group("ndc"),
                "NDC PREFIX": ndc_prefix,
                "DESCRIPTION": description,
                "SIZE/DSG": pkg_size,
                "LOT#": lot,
                "EXP.DATE": exp,
                "QTY": qty,
                "PARTIAL": partial,
                "UNIT_PRICE": m.group("unit").replace(",", ""),
                "EXTENDED_PRICE": m.group("extended").replace(",", "")
            })
            print(f"[PDF DEBUG] Row pattern matched and parsed: {rows[-1]}")
            return

    parts = body.split()
    qty = lot = exp = ""
    while parts:
        token = parts[-1]
        if re.fullmatch(r"\d+", token):
            qty = parts.pop()
        elif re.fullmatch(r"(?:\d{2}/\d{2}/\d{4}|\d{1,2}/\d{4})", token):
            exp = parts.pop()
        elif re.fullmatch(r"[A-Z0-9]{4,10}", token):
            lot = parts.pop()
        else:
            break
    description = " ".join(parts)
    rows.append({
        "NDC/UPC": m.group("ndc"),
        "NDC PREFIX": ndc_prefix,
        "DESCRIPTION": description,
        "LOT#": lot,
        "EXP.DATE": exp,
        "QTY": qty,
        "UNIT_PRICE": m.group("unit").replace(",", ""),
        "EXTENDED_PRICE": m.group("extended").replace(",", "")
    })
    print(f"[PDF DEBUG] Row pattern matched and parsed: {rows[-1]}")

def _packing_slip_try_emit(buffer, rows, ndc_prefix=""):
    buffer = re.sub(r"\s+", " ", buffer).strip()
    print(
        f"[PDF DEBUG] Packing-slip emit attempt; "
        f"prefix={ndc_prefix!r}; buffer={buffer}"
    )
    state_match = re.match(r"^([A-Z]{2})\s*-\s*", buffer)
    if state_match:
        buffer = buffer[state_match.end():].lstrip()
    ndc_match = re.match(
        rf"^({NDC_IDENTIFIER})(?![A-Z0-9])\s*(.+)$",
        buffer,
        re.I
    )
    currency_pattern = r"\$\s*([\d,]+(?:\s+\d{3})*)\s*\.\s*(\d{2})"
    price_matches = list(re.finditer(currency_pattern, buffer))
    if len(price_matches) < 2:
        price_matches = list(
            re.finditer(
                r"([\d,]+(?:\s+\d{3})*)\s*\.\s*(\d{2})",
                buffer
            )
        )
    expiry_match = re.search(
        r"(?<!\S)(\d{1,2}/\d{4}|\d{1,2}/\d{1,2}/\d{4})(?!\S)",
        buffer
    )
    if not ndc_match:
        print("[PDF DEBUG] Packing-slip buffer rejected: NDC not found")
        return
    if not expiry_match:
        print("[PDF DEBUG] Packing-slip buffer rejected: expiry not found")
        return

    def format_price(match):
        if match is None:
            return ""
        amount = re.sub(r"[\s,]", "", match.group(1))
        return f"{amount}.{match.group(2)}"

    unit_price = format_price(price_matches[-2] if len(price_matches) >= 2 else None)
    extended_price = format_price(price_matches[-1] if len(price_matches) >= 2 else None)
    before_expiry = buffer[ndc_match.end(1):expiry_match.start()].strip()
    description_parts = before_expiry.split()
    if len(description_parts) < 2:
        print(
            "[PDF DEBUG] Packing-slip buffer rejected: description/lot "
            f"tokens missing before expiry: {before_expiry!r}"
        )
        return

    lot = description_parts.pop()
    description = " ".join(description_parts)
    trailing_end = (
        price_matches[0].start()
        if price_matches
        else len(buffer)
    )
    trailing = buffer[expiry_match.end():trailing_end].split()
    numeric_fields = [
        token for token in trailing
        if re.fullmatch(r"\d+", token)
    ]
    if len(numeric_fields) < 2:
        print(
            "[PDF DEBUG] Packing-slip buffer rejected: package/quantity "
            f"numbers missing after expiry: {trailing!r}"
        )
        return

    pkg_size, units_per_pkg = numeric_fields[:2]
    quantity_fields = numeric_fields[2:]
    full_qty = ""
    partial_qty = ""
    if len(quantity_fields) >= 2:
        full_qty, partial_qty = quantity_fields[-2:]
    elif quantity_fields:
        value = quantity_fields[0]
        try:
            unit_price_value = float(unit_price)
            extended_value = float(extended_price)
            package_size_value = float(pkg_size)
            units_per_package_value = float(units_per_pkg)
            extended_quantity = extended_value / unit_price_value
            full_error = abs(extended_quantity - float(value))
            partial_error = abs(
                extended_quantity * package_size_value
                / units_per_package_value
                - float(value)
            )
            if partial_error < full_error:
                partial_qty = value
            else:
                full_qty = value
        except (TypeError, ValueError, ZeroDivisionError):
            full_qty = value

    rows.append({
        "NDC/UPC": ndc_match.group(1),
        "NDC PREFIX": ndc_prefix,
        "DESCRIPTION": description,
        "SIZE/DSG": pkg_size,
        "LOT#": lot,
        "EXP.DATE": expiry_match.group(1),
        "F/P/E": "",
        "QTY": full_qty,
        "PARTIAL": partial_qty,
        # The last two monetary values in the source row are Price and Est Value.
        "UNIT COST": unit_price,
        "EXTENDED COST": extended_price,
        "Quantity": "",
        "Concatenate": ""
    })
    print(f"[PDF DEBUG] Packing-slip row parsed: {rows[-1]}")

def _packing_slip_wrapped_marker_rows(words):
    lines = []
    for word in sorted(words, key=lambda item: (item["top"], item["x0"])):
        if lines and abs(word["top"] - lines[-1]["top"]) <= 3:
            lines[-1]["words"].append(word)
        else:
            lines.append({"top": word["top"], "words": [word]})

    ndc_words = [
        word for word in words
        if re.fullmatch(r"\d{10,11}", word["text"])
    ]
    wrapped_rows = []
    for line in lines:
        line_words = sorted(line["words"], key=lambda item: item["x0"])
        for marker_index, marker_word in enumerate(line_words):
            marker_text = marker_word["text"].strip().upper()
            marker_text = marker_text.replace("–", "-").replace("—", "-")
            marker_match = re.fullmatch(r"(GA|VA)(?:\s*-)?", marker_text)
            if not marker_match:
                continue

            marker_indices = {marker_index}
            has_dash = marker_text.endswith("-")
            if (
                not has_dash
                and marker_index + 1 < len(line_words)
                and line_words[marker_index + 1]["text"].strip() in {"-", "–", "—"}
            ):
                marker_indices.add(marker_index + 1)
            elif not has_dash:
                continue

            marker_x = marker_word["x0"]
            marker_top = line["top"]
            nearby_ndcs = [
                word for word in ndc_words
                if 0 < word["top"] - marker_top <= 20
                and abs(word["x0"] - marker_x) <= 15
            ]
            if not nearby_ndcs:
                continue

            ndc_word = min(
                nearby_ndcs,
                key=lambda word: (
                    word["top"] - marker_top,
                    abs(word["x0"] - marker_x)
                )
            )
            row_details = [
                word["text"]
                for index, word in enumerate(line_words)
                if index not in marker_indices
            ]
            if not row_details:
                continue

            wrapped_rows.append((
                ndc_word["text"],
                f"{marker_match.group(1)} -",
                " ".join([ndc_word["text"], *row_details])
            ))
            break

    return wrapped_rows

def _packing_slip_prices_by_ndc(page):
    words = page.extract_words(x_tolerance=2, y_tolerance=3)
    ndc_words = [
        word for word in words
        if re.fullmatch(r"\d{10,11}", word["text"])
    ]
    if not ndc_words:
        return {}

    first_item_top = min(word["top"] for word in ndc_words)
    header_words = [
        word for word in words
        if word["top"] < first_item_top
    ]
    price_header = next(
        (word for word in header_words if word["text"].casefold() == "price"),
        None
    )
    value_header = next(
        (
            word for word in header_words
            if word["text"].casefold() in {"est", "value"}
        ),
        None
    )
    if price_header is None or value_header is None:
        return {}

    price_x = (price_header["x0"] + price_header["x1"]) / 2
    value_x = (value_header["x0"] + value_header["x1"]) / 2
    prices = {}
    for ndc_word in ndc_words:
        row_words = [
            word for word in words
            if abs(word["top"] - ndc_word["top"]) <= 2.5
        ]
        amounts = {"UNIT COST": [], "EXTENDED COST": []}
        for word in row_words:
            if not re.fullmatch(r"\$?[\d,]+\.\d{2}", word["text"]):
                continue
            word_x = (word["x0"] + word["x1"]) / 2
            column = (
                "UNIT COST"
                if abs(word_x - price_x) <= abs(word_x - value_x)
                else "EXTENDED COST"
            )
            amounts[column].append(word["text"].replace("$", "").replace(",", ""))

        if amounts["UNIT COST"] and amounts["EXTENDED COST"]:
            prices[ndc_word["text"]] = (
                amounts["UNIT COST"][-1],
                amounts["EXTENDED COST"][-1]
            )
    return prices

def parse_packing_slip(pdf_path):
    rows = []
    ndc_pattern = re.compile(
        rf"(?<![A-Z0-9])(?P<ndc>{NDC_IDENTIFIER})(?![A-Z0-9])",
        re.IGNORECASE
    )
    prefix_before_ndc_pattern = re.compile(
        r"(?:^|\s)(?P<prefix>GA|VA)\s*-\s*$",
        re.IGNORECASE
    )
    marker_ndc_pattern = re.compile(
        r"(?P<prefix>GA|VA)\s*-\s*"
        rf"(?P<ndc>{NDC_IDENTIFIER})(?![A-Z0-9])",
        re.IGNORECASE
    )
    with pdfplumber.open(pdf_path) as pdf:
        for page_number, page in enumerate(pdf.pages, start=1):
            text = page.extract_text()
            if not text:
                print(
                    f"[PDF DEBUG] Packing slip page {page_number}: "
                    "no extractable text"
                )
                continue
            print(
                f"\n[PDF DEBUG] Packing-slip parser input "
                f"({os.path.basename(pdf_path)}, page {page_number}):"
            )
            page_rows = []
            wrapped_rows = _packing_slip_wrapped_marker_rows(
                page.extract_words(x_tolerance=2, y_tolerance=3)
            )
            rebuilt_rows = []
            for ndc_value, ndc_prefix, row_buffer in wrapped_rows:
                candidate_rows = []
                print(
                    f"[PDF DEBUG] Rebuilding wrapped {ndc_prefix} NDC "
                    f"{ndc_value} from its aligned detail row"
                )
                _packing_slip_try_emit(
                    row_buffer,
                    candidate_rows,
                    ndc_prefix
                )
                rebuilt_rows.extend(candidate_rows)

            paired_marker_text = re.sub(
                r"(?m)^[^\r\n]*?(?P<prefix>GA|VA)[ \t]*-[ \t]*"
                r"(?P<marker_tail>[^\r\n]*)\r?\n"
                r"[ \t]*(?P<ndc>\d{10,11})(?!\d)"
                r"(?P<ndc_tail>[^\r\n]*)",
                lambda match: " ".join(
                    part for part in (
                        f"{match.group('prefix').upper()} -",
                        match.group("ndc"),
                        match.group("marker_tail").strip(),
                        match.group("ndc_tail").strip()
                    ) if part
                ),
                text,
                flags=re.IGNORECASE
            )
            normalized_text = re.sub(
                r"\s+",
                " ",
                paired_marker_text
            ).strip()
            if paired_marker_text != text:
                print(
                    "[PDF DEBUG] Joined split marker/NDC line before "
                    f"matching on page {page_number}"
                )
            item_matches = list(ndc_pattern.finditer(normalized_text))
            marker_matches = list(
                marker_ndc_pattern.finditer(normalized_text)
            )
            marker_by_ndc_start = {
                match.start("ndc"): match
                for match in marker_matches
            }
            for marker_match in marker_matches:
                if not any(
                    match.start() == marker_match.start("ndc")
                    for match in item_matches
                ):
                    item_matches.append(marker_match)
            item_matches.sort(key=lambda match: (
                match.start("ndc")
                if "ndc" in match.re.groupindex
                else match.start()
            ))
            print(
                f"[PDF DEBUG] Found {len(item_matches)} NDC item boundaries "
                f"on page {page_number}"
            )
            for item_index, item_match in enumerate(item_matches):
                identifier_start = (
                    item_match.start("ndc")
                    if "ndc" in item_match.re.groupindex
                    else item_match.start()
                )
                ndc_value = (
                    item_match.group("ndc")
                    if "ndc" in item_match.re.groupindex
                    else item_match.group(0)
                )
                item_end = (
                    (
                        item_matches[item_index + 1].start("ndc")
                        if "ndc" in item_matches[item_index + 1].re.groupindex
                        else item_matches[item_index + 1].start()
                    )
                    if item_index + 1 < len(item_matches)
                    else len(normalized_text)
                )
                item_buffer = normalized_text[identifier_start:item_end].strip()
                prefix_context = normalized_text[
                    max(0, identifier_start - 24):identifier_start
                ]
                prefix_match = prefix_before_ndc_pattern.search(
                    prefix_context
                )
                marker_match = marker_by_ndc_start.get(identifier_start)
                item_prefix = (
                    f"{marker_match.group('prefix').upper()} -"
                    if marker_match
                    else f"{prefix_match.group('prefix').upper()} -"
                    if prefix_match
                    else ""
                )
                print(
                    f"[PDF DEBUG] NDC {ndc_value} item segment; "
                    f"prefix={item_prefix!r}; buffer={item_buffer}"
                )
                _packing_slip_try_emit(
                    item_buffer,
                    page_rows,
                    item_prefix
                )

            row_identity_fields = (
                "NDC/UPC",
                "SIZE/DSG",
                "LOT#",
                "EXP.DATE",
                "QTY",
                "PARTIAL",
                "UNIT COST",
                "EXTENDED COST"
            )
            for rebuilt_row in rebuilt_rows:
                identity = tuple(
                    rebuilt_row.get(field, "")
                    for field in row_identity_fields
                )
                matching_row = next(
                    (
                        row for row in page_rows
                        if tuple(
                            row.get(field, "")
                            for field in row_identity_fields
                        ) == identity
                    ),
                    None
                )
                if matching_row:
                    if not matching_row.get("NDC PREFIX"):
                        matching_row["NDC PREFIX"] = rebuilt_row["NDC PREFIX"]
                else:
                    page_rows.append(rebuilt_row)

            prices_by_ndc = _packing_slip_prices_by_ndc(page)
            for row in page_rows:
                amounts = prices_by_ndc.get(str(row["NDC/UPC"]))
                if amounts:
                    row["UNIT COST"], row["EXTENDED COST"] = amounts
                print(f"[PDF DEBUG] Parsed packing-slip row: {row}")
            rows.extend(page_rows)
    print(f"[PDF DEBUG] Packing-slip rows returned: {len(rows)}")
    return rows

_PHARMALOGISTICS_ROW_PATTERN = re.compile(
    r"^\s*(?P<ndc>\d{10,11})\s+"
    r"(?P<description>.+?)\s+"
    r"(?P<size>\S+)\s+"
    r"(?P<qty>\d+(?:\.\d+)?)\s+"
    r"(?P<ext_qty>\d+(?:\.\d+)?)\s+"
    r"(?P<dea>\S+)\s+"
    r"(?P<lot>\S+)\s+"
    r"(?P<exp>\d{1,2}/\d{1,2}/\d{4})\s+"
    r"\$?(?P<unit_price>\d[\d,]*(?:\.\d+)?)\s+"
    r"\$?(?P<extended_price>\d[\d,]*(?:\.\d+)?)\s+"
    r"(?P<line>\d+)\s*$",
    re.I
)

_PHARMALOGISTICS_IGNORED_LINE = re.compile(
    r"^(?:NDC\s*#?|PRODUCT\b|SIZE/?\s*DSG|QTY\b|EXT\s+QTY\b|"
    r"DEA\b|LOT\s*#?|EXP(?:IRATION)?\s*DATE|WAC\s+PRICE|"
    r"\$\s*AMT|LINE\b|PAGE\s+\d+|RETURN\s+GOODS|RETURN\s+TO\b|"
    r"DEBIT\s+DATE\b|ORIGINATING\s+CUSTOMER\b|WHOLESALER\b|"
    r"INDUSTRY\b|CONTACT\b|PHONE\b|TOTAL\b|"
    r"A\.\s*WHOLESALER ACQUISITION COST\b|"
    r"B\.\s*\*?\s*-\s*ITEM PURCHASED\b)",
    re.I
)

_PHARMALOGISTICS_FOOTER_START = re.compile(
    r"wholesaler\s+acquisition\s+cost|first\s+data\s+bank|"
    r"item\s+purchased\s+under\s+340\s*b|"
    r"please\s+forward\s+return\s+authorization|"
    r"manufacturer\s+may\s+agree\s+to\s+sell",
    re.I
)

def parse_pharmalogistics(pdf_path):
    rows = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue

            buffer = ""
            for line in text.splitlines():
                line = line.strip()
                if not line:
                    continue
                if _PHARMALOGISTICS_FOOTER_START.search(line):
                    if buffer:
                        _pharmalogistics_try_emit(buffer, rows)
                        buffer = ""
                    break
                if _PHARMALOGISTICS_IGNORED_LINE.search(line):
                    if buffer:
                        _pharmalogistics_try_emit(buffer, rows)
                        buffer = ""
                    continue
                if re.match(r"^\d{10,11}\b", line):
                    if buffer:
                        _pharmalogistics_try_emit(buffer, rows)
                    buffer = line
                    parsed_row = _pharmalogistics_row(buffer)
                    if parsed_row:
                        rows.append(parsed_row)
                        buffer = ""
                elif buffer:
                    buffer = f"{buffer} {line}"
                    parsed_row = _pharmalogistics_row(buffer)
                    if parsed_row:
                        rows.append(parsed_row)
                        buffer = ""
            if buffer:
                _pharmalogistics_try_emit(buffer, rows)
    return rows

def _pharmalogistics_row(buffer):
    match = _PHARMALOGISTICS_ROW_PATTERN.match(
        re.sub(r"\s+", " ", buffer).strip()
    )
    if not match:
        return None

    description = match.group("description").strip()
    footer_match = _PHARMALOGISTICS_FOOTER_START.search(description)
    if footer_match:
        description = description[:footer_match.start()].rstrip()

    return {
        "NDC/UPC": match.group("ndc"),
        "DESCRIPTION": description,
        "SIZE/DSG": match.group("size"),
        "LOT#": match.group("lot"),
        "EXP.DATE": match.group("exp"),
        "F/P/E": "",
        "QTY": match.group("qty"),
        "PARTIAL": "",
        "UNIT COST": match.group("unit_price").replace(",", ""),
        "EXTENDED COST": match.group("extended_price").replace(",", ""),
        "LINE": match.group("line")
    }

def _pharmalogistics_try_emit(buffer, rows):
    parsed_row = _pharmalogistics_row(buffer)
    if parsed_row:
        rows.append(parsed_row)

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

def extract_processed_for_name(page):
    words = page.extract_words(x_tolerance=2, y_tolerance=3)
    for processed_word in words:
        if processed_word["text"].casefold() != "processed":
            continue

        ship_word = next(
            (
                word for word in words
                if word["text"].casefold() == "ship"
                and abs(word["top"] - processed_word["top"]) <= 2
            ),
            None
        )
        column_left = (
            (ship_word["x0"] + processed_word["x0"]) / 2
            if ship_word
            else processed_word["x0"] - 60
        )
        value_words = [
            word for word in words
            if word["x0"] >= column_left
            and processed_word["bottom"] < word["top"] <= processed_word["bottom"] + 35
        ]
        if not value_words:
            continue

        first_row_top = min(word["top"] for word in value_words)
        return " ".join(
            word["text"]
            for word in sorted(
                (
                    word for word in value_words
                    if abs(word["top"] - first_row_top) <= 2
                ),
                key=lambda word: word["x0"]
            )
        ).strip()
    return ""

def extract_remit_to_lines(page):
    words = page.extract_words(x_tolerance=2, y_tolerance=3)
    for remit_word in words:
        if not re.sub(
            r"[^a-z]", "", remit_word["text"].casefold()
        ).startswith("remit"):
            continue

        header_words = sorted(
            (
                word for word in words
                if abs(word["top"] - remit_word["top"]) <= 2
            ),
            key=lambda word: word["x0"]
        )
        remit_index = next(
            (
                index for index, word in enumerate(header_words)
                if word is remit_word
            ),
            None
        )
        if remit_index is None:
            continue

        label_text = ""
        label_end_index = None
        for index in range(remit_index, len(header_words)):
            label_text += re.sub(
                r"[^a-z]", "",
                header_words[index]["text"].casefold()
            )
            if label_text in {"remitto", "remitpaymentto"}:
                label_end_index = index
                break
            if not "remitpaymentto".startswith(label_text):
                break
        if label_end_index is None:
            continue

        remit_end = header_words[label_end_index]["x1"]
        next_header = next(
            (
                word for word in header_words[label_end_index + 1:]
                if re.sub(
                    r"[^a-z]", "", word["text"].casefold()
                ).startswith(("ship", "processed"))
            ),
            None
        )
        column_right = (
            (remit_end + next_header["x0"]) / 2
            if next_header is not None
            else remit_end + 200
        )
        content_words = [
            word for word in words
            if word["top"] > remit_word["bottom"]
            and word["top"] <= remit_word["bottom"] + 85
            and word["x0"] >= 0
            and word["x1"] < column_right
        ]
        if not content_words:
            return []

        lines = []
        for word in sorted(content_words, key=lambda item: (item["top"], item["x0"])):
            if not lines or abs(lines[-1][0] - word["top"]) > 2:
                lines.append([word["top"], word["text"]])
            else:
                lines[-1][1] += " " + word["text"]
        return [line[1].strip() for line in lines]
    return []

def extract_header_details(pdf_path):
    remit_to = ""
    invoice_date = ""
    customer_name = ""

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages[:2]:
            text = page.extract_text() or ""
            if not text:
                continue

            # Prefer the left-hand remit column over text-flow order, which
            # can combine all three customer/address columns on one line.
            remit_lines = extract_remit_to_lines(page) or []

            # 3. BUILD REMIT-TO TEXT
            remit_to = " ".join(remit_lines).strip()
            rt_lower = remit_to.lower()
            full_text_lower = text.lower()

            # 4. EXISTING FALLBACK KEYWORD LOGIC
            if not any(x in rt_lower for x in [
                "mckesson", "cardinal", "cencora",
                "sam's club", "sams club", "sam club"
            ]):
                if (
                    "mckesson" in full_text_lower
                    or "@mckesson" in full_text_lower
                    or "psas" in full_text_lower
                ):
                    remit_to += " mckesson"

                elif any(x in full_text_lower for x in [
                    "cardinal", "albertsons", "cvs"
                ]):
                    remit_to += " cardinal"

                elif any(x in full_text_lower for x in [
                    "cencora", "amerisourcebergen",
                    "amerisource", "walgreens"
                ]):
                    remit_to += " cencora"

                elif any(x in full_text_lower for x in [
                    "sam's club", "sams club", "sam club"
                ]):
                    remit_to += " sam's club"

            # 5. EXISTING CUSTOMER IDENTIFICATION
            rt_lower = remit_to.lower()

            if any(x in rt_lower for x in [
                "mckesson", "@mckesson", "psas"
            ]):
                customer_name = "MCKESSON"

            elif any(x in rt_lower for x in [
                "cardinal", "cvs", "albertsons"
            ]):
                customer_name = "CARDINAL"

            elif any(x in rt_lower for x in [
                "cencora", "amerisourcebergen",
                "amerisource", "walgreens", "cgp"
            ]):
                customer_name = "CENCORA"

            else:
                remit_customer_name = next(
                    (line for line in remit_lines if line.strip()),
                    ""
                )
                processed_for_name = extract_processed_for_name(page)
                if re.search(
                    r"\b(?:ship\s+to|processed\s+for|remit\s+payment\s+to)\b",
                    remit_customer_name,
                    re.I
                ):
                    remit_customer_name = ""
                elif processed_for_name and (
                    remit_customer_name.casefold()
                    == processed_for_name.casefold()
                    or remit_customer_name.casefold().startswith(
                        processed_for_name.casefold() + " "
                    )
                ):
                    remit_customer_name = processed_for_name
                customer_name = (
                    remit_customer_name
                    or processed_for_name
                    or "UNKNOWN"
                )

            # 6. INVOICE DATE - KEEP EXISTING LOGIC
            date_match = re.search(
                r"(Invoice Date|Date)[:\-]?\s*"
                r"(\d{2}[/-]\d{2}[/-]\d{4})",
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
for file in pdf_files:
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
    is_third_party_group = bool(
        re.search(r"\bTHIRD[\s_-]*PARTY\b", str(group_value), re.I)
    )
    print(
        f"Third-party sales verification mode: {is_third_party_group} "
        f"(Group: {group_value!r}, Customer Type: {customer_type!r})"
    )
    is_mha_gpo_cencora = str(prefix_value).strip().upper().startswith("MHA")
    if is_mha_gpo_cencora:
        pricing_value = "MHA GPO-CENCORA"
    standard_fallback_comment = (
        "Standard pricing given"
        if is_third_party_group or not prefix_in_list
        else "Standard pricing approved as there was no contract pricing found"
    )
    excel_path = os.path.join(EXCEL_DIR, file.replace(".pdf", ".xlsx"))
    lines = extract_lines(pdf_path)
    print(f"\n[PDF DEBUG] Extracted lines for {file} ({len(lines)} lines):")
    for line_number, line in enumerate(lines, start=1):
        print(f"[PDF DEBUG] {line_number:04d}: {line}")
    ndc_candidates = [
        (line_number, match.group(0), line)
        for line_number, line in enumerate(lines, start=1)
        for match in re.finditer(r"\b\d{10,11}\b", line)
    ]
    print(
        f"[PDF DEBUG] NDC candidates in extracted text for {file}: "
        f"{len(ndc_candidates)}"
    )
    for line_number, ndc, line in ndc_candidates:
        print(
            f"[PDF DEBUG] NDC candidate {ndc} at extracted line "
            f"{line_number}: {line}"
        )
    vendor = detect_vendor(" ".join(lines))
    print(f"[PDF DEBUG] Detected vendor for {file}: {vendor}")
    rows = []
    summary = {}
    summary_rows = []
    right_summary_rows = []
    pdf_name = os.path.splitext(file)[0]
    remit_to = ""
    invoice_date = extracted_invoice_date_from_pdf(pdf_path)
    customer_name = ""
    remit_to, header_invoice_date, customer_name = extract_header_details(
        pdf_path
    )
    is_mckesson_customer = (
        "MCKESSON" in str(customer_name or "").upper()
        or "MCKESSON" in str(remit_to or "").upper()
    )
    invoice_date = header_invoice_date or invoice_date
    filtered_lookup_df = filter_contract_rows_by_invoice_date(
        filtered_lookup_df,
        invoice_date
    )
    filtered_lookup_df = filtered_lookup_df.sort_values(
        by=["Price", "Start Date", "End Date"],
        ascending=[True, False, False]
    ).drop_duplicates(subset=["NDC_MATCH"], keep="first")
    sales_type = str(customer_name).strip().upper()
    known_sales_types = {"MCKESSON", "CENCORA", "CARDINAL"}
    if not sales_type or sales_type in {"UNKNOWN", "GENERAL"}:
        sales_type = "GENERAL"
    customer_sales_display_columns = {
        "MCKESSON": "Mckesson Sales Verification",
        "CENCORA": "Cencora Sales Verification",
        "CARDINAL": "Cardinal Sales Verification",
    }
    selected_customer_sales_column = customer_sales_display_columns.get(
        sales_type
    )
    if sales_type not in known_sales_types and sales_type != "GENERAL":
        selected_customer_sales_column = (
            f"{customer_name.strip()} Sales Verification"
        )
    # print(
    #     f"[PDF DEBUG] Header customer for {file}: "
    #     f"{customer_name!r}; remit-to: {remit_to!r}"
    # )
    if vendor == "PHARMALINK":
        rows = parse_pharmalink_v2(pdf_path)
    elif vendor == "PHARMALOGISTICS":
        rows = parse_pharmalogistics(pdf_path)
    elif vendor in {"INMAR", "PACKINGSLIP"}:
        rows = (
            parse_packing_slip(pdf_path)
            if vendor == "PACKINGSLIP"
            else parse_inmar(pdf_path)
        )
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
            if configured_mop and "MOP" in temp_lookup.columns:
                normalized_lookup_mops = temp_lookup["MOP"].map(
                    normalize_contract_mop
                )
                filtered_lookup_df = temp_lookup.loc[
                    owner_match & normalized_lookup_mops.eq(mop_value)
                ].copy()
            elif configured_mop:
                print(
                    "Contract lookup is missing Product MOP; "
                    f"refusing to use {mop_value!r} pricing without a MOP match"
                )
                filtered_lookup_df = temp_lookup.iloc[0:0].copy()
            if filtered_lookup_df.empty:
                print("No contract matched owner and MOP")
            # Final cleanup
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

            if configured_mop and "MOP" in filtered_lookup_df.columns:
                normalized_lookup_mops = lookup_df["MOP"].map(
                    normalize_contract_mop
                )
                filtered_lookup_df = lookup_df.loc[
                    owner_match & normalized_lookup_mops.eq(required_mop)
                ].copy()
            elif configured_mop:
                print(
                    "Contract lookup is missing Product MOP; "
                    f"refusing to use {required_mop!r} pricing without a MOP match"
                )
                filtered_lookup_df = lookup_df.iloc[0:0].copy()

        rows_before_date_filter = len(filtered_lookup_df)
        filtered_lookup_df = filter_contract_rows_by_invoice_date(
            filtered_lookup_df,
            invoice_date
        )
        print(
            "Contract rows after invoice-date filter: "
            f"{len(filtered_lookup_df)} of {rows_before_date_filter}"
        )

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
        if remit_to:
            rt = remit_to.lower()
            if "mckesson" in rt:
                sales_type = "MCKESSON"
            elif "cencora" in rt or "walgreen" in rt:
                sales_type = "CENCORA"
   
    if not rows:
        print(f"No rows parsed from {file} (detected vendor: {vendor})")
        continue
    print(f"[PDF DEBUG] Parsed row dictionaries for {file}:")
    for row_number, row in enumerate(rows, start=1):
        print(f"[PDF DEBUG] Row {row_number}: {row}")
    df = pd.DataFrame(rows)
    if "NDC PREFIX" not in df.columns:
        df["NDC PREFIX"] = ""
    for output_column, source_column in (
        ("UNIT COST", "UNIT_PRICE"),
        ("UNIT COST", "Price"),
        ("EXTENDED COST", "EXTENDED_PRICE")
    ):
        matched_source_column = next(
            (
                column for column in df.columns
                if str(column).strip().casefold()
                == source_column.casefold()
            ),
            None
        )
        if matched_source_column is None:
            continue
        source_values = df[matched_source_column].replace(
            r"^\s*$",
            pd.NA,
            regex=True
        )
        if output_column in df.columns:
            existing_values = df[output_column].replace(
                r"^\s*$",
                pd.NA,
                regex=True
            )
            df[output_column] = existing_values.combine_first(source_values)
        else:
            df[output_column] = source_values
    third_party_low_credit = False
    third_party_credit_comment = (
        "Denied: Estimated credit amount is  less then $15.00  "
        "and is not eligible for return as per policy"
    )
    print(f"Parsed {len(df)} rows from {file}")
    print(f"[PDF DEBUG] DataFrame after cost-column normalization for {file}:")
    print(df.to_string(index=False))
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
if "df" not in locals():
    raise SystemExit(
        "No rows were parsed from any PDF. Check that the PDF folder "
        "contains a supported report with readable item rows."
    )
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
        .map(normalize_ndc)
    )
    standard_df["Standard Price"] = pd.to_numeric(
        standard_df["Standard Price"]
        .astype(str)
        .str.replace(r"[$,]", "", regex=True)
        .str.strip(),
        errors="coerce"
    )
    standard_df = standard_df.loc[
        standard_df["NDC_MATCH"].ne("")
        & standard_df["Standard Price"].notna()
    ].drop_duplicates(subset=["NDC_MATCH"], keep="first")
    standard_price_map = (
        standard_df.set_index("NDC_MATCH")["Standard Price"].to_dict()
    )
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
    df["Standard Price"] = df["NDC/UPC"].map(
        lambda value: lookup_standard_price(value, standard_price_map)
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
    standard_fallback_rows = (
        df["Contract Price"].isna()
        & df["Standard Price"].notna()
    )
    if is_mckesson_customer:
        standard_fallback_rows &= customer_unit_costs(df).isna()
    df.loc[
        standard_fallback_rows,
        "Customer Comments"
    ] = standard_fallback_comment
    if is_mckesson_customer:
        no_contract_with_customer_cost = (
            df["Contract Price"].isna()
            & customer_unit_costs(df).notna()
        )
        df.loc[
            no_contract_with_customer_cost,
            "Customer Comments"
        ] = "Customer Pricing  approved as there was no contract pricing found"
    df.loc[
        df["Contract Price"].isna() & df["Standard Price"].isna(),
        "Customer Comments"
    ] = "Denied: No pricing found"
    if is_mckesson_customer:
        no_contract_rows = pd.to_numeric(
            df["Contract Price"], errors="coerce"
        ).isna()
        customer_costs = customer_unit_costs(df)
        has_customer_cost = no_contract_rows & customer_costs.notna()
        no_available_price = no_contract_rows & customer_costs.isna()
        df.loc[
            has_customer_cost,
            "Unit Price approved by Lifestar"
        ] = customer_costs.loc[has_customer_cost].map(round_money)
        df.loc[
            has_customer_cost,
            "Customer Comments"
        ] = "Customer Pricing  approved as there was no contract pricing found"
        df.loc[
            no_available_price,
            "Unit Price approved by Lifestar"
        ] = float("nan")
        df.loc[
            no_available_price,
            "Customer Comments"
        ] = "Denied: No contract pricing or unit cost found"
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
                fpe = str(row.get("F/P/E", "") or "").strip().upper()
                # E → qty / dosage
                if fpe == "E":
                    dosage_val = float(row["Dosage"]) if row["Dosage"] else 0
                    return f"{round(qty_val / dosage_val, 4):.4f}" if dosage_val != 0 else ""
                # P → qty * partial %
                elif fpe == "P":
                    partial = row["PARTIAL"]
                    partial_val = float(partial.replace('%', '')) / 100 if partial else 1
                    return f"{round(qty_val * partial_val, 4):.4f}"
                elif not fpe and str(row.get("PARTIAL", "")).strip():
                    partial_val = float(row["PARTIAL"])
                    package_size = float(row.get("SIZE/DSG", 0))
                    if package_size > 0:
                        return (
                            f"{round(qty_val + partial_val / package_size, 4):.4f}"
                        )
                # F and rows without an F/P/E value use quantity as-is.
                elif fpe in {"", "F"}:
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
    standard_fallback_rows = (
        df["Contract Price"].isna()
        & df["Standard Price"].notna()
    )
    if is_mckesson_customer:
        standard_fallback_rows &= customer_unit_costs(df).isna()
    df.loc[
        standard_fallback_rows,
        "Customer Comments"
    ] = standard_fallback_comment
    if is_mckesson_customer:
        no_contract_with_customer_cost = (
            df["Contract Price"].isna()
            & customer_unit_costs(df).notna()
        )
        df.loc[
            no_contract_with_customer_cost,
            "Customer Comments"
        ] = "Customer Pricing  approved as there was no contract pricing found"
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
                approved_unit_price = pd.to_numeric(
                    df["Unit Price approved by Lifestar"],
                    errors="coerce"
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
                    & (customer_cost < approved_unit_price)
                    & pd.to_numeric(
                        df["Contract Price"], errors="coerce"
                    ).isna()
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
    expiry_key_column = next(
        (
            column for column in sales_df.columns
            if normalize_lookup_header(column) in {
                "KEY",
                "NDCANDLOT",
                "NDCLOT",
                "NDCPLUSLOT",
                "SAPNDCLOT"
            }
        ),
        None
    )
    expiry_date_column = next(
        (
            column for column in sales_df.columns
            if normalize_lookup_header(column) in {
                "SAPEXPIRYDATE",
                "EXP",
                "EXPIRY",
                "EXPIRYDATE",
                "EXPIRATIONDATE"
            }
        ),
        None
    )
    if expiry_key_column is None or expiry_date_column is None:
        raise ValueError(
            "Sales_Data.xlsx must contain an NDC+lot key and expiry-date column"
        )

    sales_expiry_lookup = sales_df[
        [expiry_key_column, expiry_date_column]
    ].copy()
    sales_expiry_lookup["NDC_LOT_KEY"] = sales_expiry_lookup[
        expiry_key_column
    ].map(normalize_lookup_header)
    sales_expiry_lookup = sales_expiry_lookup.loc[
        sales_expiry_lookup["NDC_LOT_KEY"].ne("")
    ].drop_duplicates(subset=["NDC_LOT_KEY"], keep="first")
    sales_expiry_map = sales_expiry_lookup.set_index("NDC_LOT_KEY")[
        expiry_date_column
    ].to_dict()

    normalized_lots = df["LOT#"].map(normalize_lookup_header)
    sap_ndc_keys = (
        df["SAP NDC"].map(normalize_ndc) + normalized_lots
    ).map(normalize_lookup_header)
    pdf_ndc_keys = (
        df["NDC/UPC"].map(normalize_ndc) + normalized_lots
    ).map(normalize_lookup_header)
    candidate_match_keys = [sap_ndc_keys, pdf_ndc_keys]
    if "Concatenate" in df.columns:
        candidate_match_keys.insert(
            0,
            df["Concatenate"].map(normalize_lookup_header)
        )

    df["SAP Expiry Date"] = pd.Series(
        pd.NaT,
        index=df.index,
        dtype="datetime64[ns]"
    )
    sales_data_lot_match = pd.Series(False, index=df.index)
    for sales_match_keys in candidate_match_keys:
        sales_data_lot_match |= sales_match_keys.isin(sales_expiry_map)
        candidate_expiry = pd.to_datetime(
            sales_match_keys.map(sales_expiry_map).map(parse_date_value),
            errors="coerce"
        )
        df["SAP Expiry Date"] = df["SAP Expiry Date"].fillna(
            candidate_expiry
        )
    df["SAP Expiry Date"] = (
        df["SAP Expiry Date"]
        .dt.strftime("%m/%d/%Y")
        .fillna("")
    )
    if "SAP Expiry Date" in df.columns:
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
                    updated_pdf_keys = (
                        df.loc[updated_ndc_indices, "NDC/UPC"]
                        .map(normalize_ndc)
                        + df.loc[updated_ndc_indices, "LOT#"]
                        .map(normalize_lookup_header)
                    ).map(normalize_lookup_header)
                    updated_expiry_values = updated_keys.map(sales_expiry_map)
                    updated_expiry_values = updated_expiry_values.fillna(
                        updated_pdf_keys.map(sales_expiry_map)
                    )
                    updated_expiry = pd.to_datetime(
                        updated_expiry_values.map(parse_date_value),
                        errors="coerce"
                    ).dt.strftime("%m/%d/%Y").fillna("")
                    current_expiry = df.loc[
                        updated_ndc_indices, "SAP Expiry Date"
                    ].fillna("").astype(str)
                    df.loc[updated_ndc_indices, "SAP Expiry Date"] = (
                        updated_expiry.where(
                            updated_expiry.ne(""),
                            current_expiry
                        )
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
                        updated_ndcs.map(
                            lambda value: lookup_standard_price(
                                value, standard_price_map
                            )
                        ),
                        errors="coerce"
                    )
                    approved_prices = contract_prices.combine_first(standard_prices)
                    updated_customer_costs = customer_unit_costs(df).loc[
                        updated_ndc_indices
                    ]
                    no_updated_contract = contract_prices.isna()
                    if is_mckesson_customer:
                        approved_prices.loc[no_updated_contract] = (
                            updated_customer_costs.loc[no_updated_contract]
                        )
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
                    if is_mckesson_customer:
                        recalculated_comments.loc[
                            no_updated_contract
                            & updated_customer_costs.notna()
                        ] = (
                            "Customer Pricing  approved as there was no "
                            "contract pricing found"
                        )
                        recalculated_comments.loc[
                            no_updated_contract
                            & updated_customer_costs.isna()
                        ] = "Denied: No contract pricing or unit cost found"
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
                cuso_search_name = ""
            elif detected_customer not in {"", "GENERAL", "UNKNOWN"}:
                source_df = sales_df
                column_name = selected_customer_sales_column
                customer_first_word = re.match(
                    r"[A-Z0-9]+",
                    str(customer_name).strip().upper()
                )
                cuso_search_name = (
                    customer_first_word.group(0)
                    if customer_first_word
                    else ""
                )
            else:
                source_df = None
                column_name = ""
                cuso_search_name = ""

            if source_df is not None and column_name:
                if source_df is not None and not source_df.empty:
                    temp_df = source_df.copy()
                    if cuso_search_name:
                        cuso_column = next(
                            (
                                col for col in temp_df.columns
                                if re.sub(
                                    r"[^A-Z0-9]", "", str(col).upper()
                                ) == "CUSO"
                            ),
                            None
                        )
                        if cuso_column is None:
                            raise ValueError(
                                "Sales_Data.xlsx is missing the CUSO column "
                                f"needed to match {customer_name!r}"
                            )
                        def normalize_cuso_first_word(value):
                            first_word = re.match(
                                r"[A-Z0-9]+",
                                str(value).strip().upper()
                            )
                            return first_word.group(0) if first_word else ""

                        temp_df = temp_df.loc[
                            temp_df[cuso_column].apply(
                                normalize_cuso_first_word
                            ).eq(cuso_search_name)
                        ].copy()
                        if temp_df.empty:
                            print(
                                f"No Sales_Data.xlsx CUSO first-word rows "
                                f"matched customer {cuso_search_name!r}"
                            )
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
            customer_sales_column = (
                "General Sales Verification"
                if is_third_party_group
                else customer_sales_columns.get(
                    str(sales_type).strip().upper(),
                    selected_customer_sales_column
                    or "General Sales Verification"
                )
            )
            if (
                not is_third_party_group
                and
                customer_sales_column in df.columns
                and "Customer Comments" in df.columns
            ):
                detected_customer_key = normalize_key(sales_type)
                if otb_sold_to_column is None:
                    print(
                        "OTB customer-specific denial check skipped: "
                        "Sold To Party Desc column is missing"
                    )
                elif detected_customer_key:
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
                                NDC_PRODUCT_PATTERN,
                                case=False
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
            elif sales_type == "CARDINAL" and "Cardinal Sales Verification" in cols:
                idx = cols.index("Cardinal Sales Verification")
                cols.insert(idx + 1, "OTB Sales")
            elif selected_customer_sales_column in cols:
                idx = cols.index(selected_customer_sales_column)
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
        "Publix Sales Verification",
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

# Sales data may not contain an expiry match for every vendor or invoice.
if "SAP Expiry Date" not in df.columns:
    df["SAP Expiry Date"] = ""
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
        "Cardinal Sales Verification",
        "Publix Sales Verification",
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
    "Cardinal Sales Verification",
    "Publix Sales Verification",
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
            "Cardinal Sales Verification",
            "Publix Sales Verification"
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
    claimed_column = (
        "EXTENDED COST"
        if "EXTENDED COST" in df.columns
        else "EXTENDED_PRICE"
        if "EXTENDED_PRICE" in df.columns
        else None
    )
    if claimed_column:
        claimed_amount = pd.to_numeric(
            df.loc[denied_mask, claimed_column]
            .astype(str)
            .str.replace(r"[$,]", "", regex=True)
            .str.strip(),
            errors="coerce"
        ).fillna(0.0)
    else:
        claimed_amount = pd.Series(
            0.0,
            index=df.index[denied_mask]
        )
    # Apply denied logic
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
    allow_customer_cost_override = pd.to_numeric(
        df["Contract Price"], errors="coerce"
    ).isna()
    final_mask = (
        (final_variance < 0)
        & final_unit_cost.notna()
        & final_not_denied
        & allow_customer_cost_override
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
    "Publix Sales Verification",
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
    "NDC PREFIX",
    "DESCRIPTION",
    "SIZE/DSG",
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
    "Publix Sales Verification",
    "OTB Sales",
    "Cold Storage",

]
# Keep the requested analysis columns in every exported workbook.
required_output_columns = [
    "Dosage",
    "Quantity",
    "Unit Price approved by Lifestar",
    "Amount approved by Lifestar",
    "Denied",
    "Price Variance",
    "Customer Comments",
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
    "Publix Sales Verification",
    "OTB Sales",
]
for column in required_output_columns:
    if column not in df.columns:
        df[column] = ""
final_columns = [col for col in final_columns if col in df.columns]
df = df[final_columns]
try:
    # Ensure column exists
    if "Customer Comments" not in df.columns:
        df["Customer Comments"] = ""
    df["Customer Comments"] = df["Customer Comments"].fillna("").astype(str)
    # STEP 1: Identify item rows by their NDC/UPC identifier.
    is_item_row = df["NDC/UPC"].astype(str).str.match(
        NDC_PRODUCT_PATTERN,
        case=False
    )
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
    customer_sales_columns = {
        "MCKESSON": "Mckesson Sales Verification",
        "CENCORA": "Cencora Sales Verification",
        "CARDINAL": "Cardinal Sales Verification",
    }
    active_sales_column = (
        "General Sales Verification"
        if is_third_party_group
        else customer_sales_columns.get(
            str(sales_type).strip().upper(),
            selected_customer_sales_column
            or "General Sales Verification"
        )
    )
    sales_cols = (
        [active_sales_column]
        if active_sales_column in df.columns
        else []
    )
    if sales_cols:
        # Ensure column exists
        if "Customer Comments" not in df.columns:
            df["Customer Comments"] = ""
        df["Customer Comments"] = df["Customer Comments"].fillna("").astype(str)
        # VALID ROWS ONLY (STRICT FILTER)
        valid_rows = (
            df["NDC/UPC"].notna() &
            df["NDC/UPC"].astype(str).str.match(
                NDC_PRODUCT_PATTERN,
                case=False
            )
        )
        # Convert ONLY product rows (CRITICAL FIX)
        for col in sales_cols:
            df.loc[valid_rows, col] = pd.to_numeric(
                df.loc[valid_rows, col], errors="coerce"
            ).fillna(0)
        # VALID ROWS ONLY (STRICT FILTER)
        valid_rows = (
            df["NDC/UPC"].notna() &
            df["NDC/UPC"].astype(str).str.match(
                NDC_PRODUCT_PATTERN,
                case=False
            )
        )
        if not is_third_party_group:
            sales_zero = (
                pd.to_numeric(
                    df[active_sales_column],
                    errors="coerce"
                )
                .fillna(0)
                .eq(0)
            )
            # DO NOT TOUCH ALREADY DENIED
            not_denied = ~df["Customer Comments"].str.contains(
                "Denied", case=False, na=False
            )
            # FINAL MASK
            mask = valid_rows & sales_zero & not_denied
            # APPLY ONLY COMMENT (NO EXTRA COLUMN, NO STRUCTURE CHANGE)
            df.loc[mask, "Customer Comments"] = (
                "Denied: Sale could not be verified"
            )
            df.loc[mask, "Unit Price approved by Lifestar"] = 0
except Exception as e:
    print("⚠ Sales verification fix failed:", e)
# HARD CLEAN: REMOVE ALL SALES VALUES FROM NON-PRODUCT ROWS
try:
    if sales_cols:
        # Identify NON-product rows (subtotal, totals, blank rows)
        non_product_rows = ~(
            df["NDC/UPC"].notna() &
            df["NDC/UPC"].astype(str).str.match(
                NDC_PRODUCT_PATTERN,
                case=False
            )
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
        NDC_PRODUCT_PATTERN,
        case=False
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
            NDC_PRODUCT_PATTERN,
            case=False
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
            approved_total = sum_money(final_approved_amounts[product_rows])
            df.loc[total_rows, "Amount approved by Lifestar"] = approved_total
            df.loc[total_rows, "Total Approved vs Claimed"] = ""
        else:
            approved_total = sum_money(final_approved_amounts[product_rows])
        third_party_low_credit = (
            is_third_party_group
            and product_rows.any()
            and approved_total < 15.00
        )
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
    if (
        sale_not_verified.any()
        and claimed_column
        and not is_third_party_group
    ):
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
# Reapply the THIRD PARTY minimum-credit policy after all denial and pricing rules.
try:
    if is_third_party_group and third_party_low_credit:
        policy_item_rows = df["NDC/UPC"].astype(str).str.match(
            NDC_PRODUCT_PATTERN,
            case=False
        )
        df.loc[policy_item_rows, "Customer Comments"] = (
            third_party_credit_comment
        )
        claimed_column = (
            "EXTENDED COST"
            if "EXTENDED COST" in df.columns
            else "EXTENDED_PRICE"
            if "EXTENDED_PRICE" in df.columns
            else None
        )
        if claimed_column:
            policy_claimed_amount = pd.to_numeric(
                df.loc[policy_item_rows, claimed_column]
                .astype(str)
                .str.replace(r"[$,]", "", regex=True)
                .str.strip(),
                errors="coerce"
            ).fillna(0.0).map(round_money)
            df.loc[
                policy_item_rows, "Amount approved by Lifestar"
            ] = 0.0
            df.loc[policy_item_rows, "Denied"] = policy_claimed_amount
            df.loc[policy_item_rows, "Price Variance"] = 0.0
            df.loc[
                policy_item_rows, "Lifestar vs Customer"
            ] = -policy_claimed_amount
            df.loc[
                policy_item_rows, "Total Approved vs Claimed"
            ] = -policy_claimed_amount
except Exception as e:
    print("Final THIRD PARTY minimum-credit policy failed:", e)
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
        NDC_PRODUCT_PATTERN,
        case=False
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
    product_ndc_mask = df["NDC/UPC"].astype(str).str.match(
        NDC_PRODUCT_PATTERN,
        case=False,
        na=False
    )
    df.loc[product_ndc_mask, "NDC/UPC"] = (
        df.loc[product_ndc_mask, "NDC/UPC"]
        .astype(str)
        .str.replace(r"\D", "", regex=True)
    )
    df.drop(columns=["NDC PREFIX"], inplace=True, errors="ignore")
    customer_sales_display_columns = {
        "MCKESSON": "Mckesson Sales Verification",
        "CENCORA": "Cencora Sales Verification",
        "CARDINAL": "Cardinal Sales Verification",
        "PUBLIX": "Publix Sales Verification",
    }
    selected_customer_sales_column = customer_sales_display_columns.get(
        str(sales_type).strip().upper()
    )
    columns_to_remove = [
        column
        for column in customer_sales_display_columns.values()
        if is_third_party_group or column != selected_customer_sales_column
    ]
    df.drop(columns=columns_to_remove, inplace=True, errors="ignore")
    print(
        "Customer-specific Sales Verification column in output:",
        selected_customer_sales_column
        if not is_third_party_group
        else "none (third-party group)"
    )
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
print(f"[PDF DEBUG] Writing customer name to B1: {customer_name!r}")
ws["C1"] = invoice_date
set_excel_date(ws["C1"], invoice_date)
for header_cell in ws[2]:
    if str(header_cell.value).strip() in {
        "Mckesson Sales Verification",
        "Cencora Sales Verification",
        "Cardinal Sales Verification",
        "Publix Sales Verification",
    }:
        ws.column_dimensions[header_cell.column_letter].hidden = False
# Place return-window thresholds directly above their matching check columns.
expiry_check_headers = {
    str(cell.value).strip(): cell.column
    for cell in ws[2]
}
six_month_header = "6 Months Expiry Check (this should be positive)"
twelve_month_header = "12 months Expiry Check (this should be negative)"
six_month_column = expiry_check_headers.get(six_month_header)
twelve_month_column = expiry_check_headers.get(twelve_month_header)
plus_180_cell = (
    ws.cell(row=1, column=six_month_column).coordinate
    if six_month_column is not None
    else None
)
minus_365_cell = (
    ws.cell(row=1, column=twelve_month_column).coordinate
    if twelve_month_column is not None
    else None
)
if plus_180_cell:
    ws[plus_180_cell] = "=C1+180"
    ws[plus_180_cell].number_format = "mm/dd/yyyy"
if minus_365_cell:
    ws[minus_365_cell] = "=C1-365"
    ws[minus_365_cell].number_format = "mm/dd/yyyy"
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
white_header_fill = PatternFill(
    start_color="FFFFFF",
    end_color="FFFFFF",
    fill_type="solid"
)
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
        cell.fill = white_header_fill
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
comments_column = next(
    (
        cell.column
        for cell in ws[2]
        if str(cell.value).strip() == "Customer Comments"
    ),
    None
)
for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
    if (
        comments_column is not None
        and str(ws.cell(row=row[0].row, column=comments_column).value or "").strip()
        == third_party_credit_comment
    ):
        continue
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
    package_size_cell = excel_cell("SIZE/DSG", row_index)
    if quantity_cell and qty_cell:
        fpe_value = (
            str(ws[fpe_cell].value or "").strip().upper()
            if fpe_cell
            else ""
        )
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
        elif fpe_value in {"", "F"}:
            partial_value = (
                str(ws[partial_cell].value or "").strip()
                if partial_cell
                else ""
            )
            if (
                not fpe_value
                and partial_value
                and partial_cell
                and package_size_cell
            ):
                quantity_formula = (
                    f'=ROUND({partial_cell}/'
                    f'{package_size_cell},4)'
                )
            else:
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
    comment_cell = excel_cell("Customer Comments", row_index)
    policy_denial_test = (
        f'{comment_cell}="{third_party_credit_comment}"'
        if comment_cell
        else "FALSE"
    )
    if unit_price_cell and quantity_cell and approved_amount_cell:
        ws[approved_amount_cell] = (
                   f'=ROUND({unit_price_cell}*{quantity_cell},2)'
               )
    if unit_price_cell and denied_cell:
           claimed_value = claimed_cell if claimed_cell else '""'
           ws[denied_cell] = (
               f'=IF({unit_price_cell}=0,{claimed_value},0)'
           )
    unit_cost_cell = next(
        (
            excel_cell(header, row_index)
            for header in ("UNIT COST", "UNIT_PRICE", "Price")
            if header in header_columns
        ),
        None
    )
    if unit_price_cell and variance_cell and approved_amount_cell and denied_cell:
        claimed_value = claimed_cell if claimed_cell else "0"
        if unit_cost_cell:
            ws[variance_cell] = (
                f'=IF({unit_price_cell}={unit_cost_cell},0,'
                f'IF({denied_cell}=0,'
                f'({claimed_value}-{approved_amount_cell}),(0)))'
            )


    # Lifestar vs Customer = Unit Price approved by Lifestar - Unit Cost.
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
        if six_month_cell and sap_expiry_cell and plus_180_cell:
            ws[six_month_cell] = (
                f'=${plus_180_cell[0]}$1-{sap_expiry_cell}'
            )

        if twelve_month_cell and sap_expiry_cell and minus_365_cell:
            ws[twelve_month_cell] = (
                f"=${minus_365_cell[0]}$1-{sap_expiry_cell}"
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
# Keep NDC text black unless its own row has a denial comment.
comments_column = header_columns.get("Customer Comments")
for row_index in range(3, ws.max_row + 1):
    row_comment = (
        str(ws.cell(row=row_index, column=comments_column).value or "").strip()
        if comments_column is not None
        else ""
    )
    if ndc_column is not None:
        ndc_cell = ws.cell(row=row_index, column=ndc_column)
        ndc_font = copy(ndc_cell.font)
        ndc_font.color = (
            "FFFF0000"
            if "denied" in row_comment.casefold()
            and row_comment != third_party_credit_comment
            else "FF000000"
        )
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