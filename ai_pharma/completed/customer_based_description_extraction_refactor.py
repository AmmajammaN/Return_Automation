import pdfplumber
import pandas as pd
import os
from datetime import datetime,timedelta
import re
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
# PATHS
PDF_DIR = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf"
OUTPUT_DIR = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\excel"
LOOKUP_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Contract_Pricing.xlsx"
SALES_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Sales_Data.xlsx"
MCKESSON_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Mckesson_SalesData.xlsx"
CENCORA_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Cencora_SalesData.xlsx"
OTB_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\OTB.xlsx"
STANDARD_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Standard_Pricing.xlsx"
DOSAGE_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Dosage_information.xlsx"
COLD_STORAGE_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Cold_Storage.xlsx"
CARDINAL_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Cardinal_SalesData.xlsx"
PREFIX_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Prefix.xlsx"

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
        match = prefix_df[
            prefix_df["Prefix"].astype(str).str.strip().str.upper() == prefix
        ]
        if match.empty:
            print(f"Prefix not found in sheet: {prefix}")
            return {}
        row = match.iloc[0]
        return {
            "Group": str(row.get("Group", "")).strip(),
            "Pricing": str(row.get("Pricing", "")).strip(),
            "Type of Customer": str(row.get("Type of Customer", "")).strip()
        }
    except Exception as e:
        print("Error in get_group_from_prefix:", e)
        return {}
    
# DETECT CUSTOMER

def detect_customer(remit_to="", full_text=""):
    # CUSTOMER DETECTION
    customer_name = detect_customer(
        remit_to,
        full_text
    )
    print("Detected Customer :", customer_name)
    combined = f"{remit_to} {full_text}".upper()
    if any(x in combined for x in [
        "CENCORA",
        "AMERISOURCE",
        "WALGREENS",
        "CGP"
    ]):
        return "CENCORA"

    elif any(x in combined for x in [
        "MCKESSON",
        "PSAS"
    ]):
        return "MCKESSON"

    elif any(x in combined for x in [
        "CARDINAL",
        "CVS",
        "ALBERTSONS"
    ]):
        return "CARDINAL"

    return "GENERAL"
    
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
lookup_df = pd.read_excel(LOOKUP_FILE)
lookup_df.columns = lookup_df.columns.str.strip()
lookup_df["Product Ref Id"] = lookup_df["Product Ref Id"].astype(str).str.strip()
lookup_df["Price"] = pd.to_numeric(
    lookup_df["Price"].astype(str).str.replace("$", "", regex=False).str.strip(),
    errors="coerce"
)
lookup_df["Owner Name"] = lookup_df["Owner Name"].astype(str).str.strip().str.upper()
lookup_df["NDC_MATCH"] = (
    lookup_df["Product Ref Id"]
    .astype(str)
    .str.replace("-", "")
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
            invoice_date_string,
            format="%m/%d/%Y",
            errors="coerce"
        )
        # Convert to MM-DD-YYYY string (for your contract_pricing filter)
        invoice_date_formatted = invoice_date.strftime("%m-%d-%Y") if not pd.isna(invoice_date) else ""        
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
standard_df = pd.read_excel(STANDARD_FILE)
standard_df.columns = standard_df.columns.str.strip()               # Normalize column names (VERY IMPORTANT)
ndc_col = [col for col in standard_df.columns if "ndc" in col.lower()][0]       # Auto-detect correct column names
price_col = [col for col in standard_df.columns if "price" in col.lower()][0]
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
otb_df.rename(columns={
    "NDC+LOT": "key"
}, inplace=True)
otb_df["key"] = otb_df["key"].astype(str).str.strip()
# COLD STORAGE LOAD LOOKUP FILE (UPDATED)
cold_df = pd.read_excel(COLD_STORAGE_FILE, sheet_name=0)
cold_df.columns = cold_df.columns.str.strip()
cold_df.rename(columns={                                            # Rename NDC column
    "NDC Code": "NDC_MATCH"
}, inplace=True)
cold_df["NDC_MATCH"] = cold_df["NDC_MATCH"].astype(str).str.strip()                             # Clean NDC
cold_df = cold_df.drop_duplicates(subset=["NDC_MATCH"], keep="first")                           # OPTIONAL: remove duplicates (keep first match)
# DOSAGE LOOKUP (MULTI-COLUMN MAPPING)
dosage_df = pd.read_excel(DOSAGE_FILE)
dosage_df.columns = dosage_df.columns.str.strip()                       # Clean columns
dosage_df.rename(columns={"NDC Code": "NDC_MATCH"}, inplace=True)                   # Rename key column
dosage_df["NDC_MATCH"] = dosage_df["NDC_MATCH"].astype(str).str.strip()                                             # Clean key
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
            exp = p.replace("/", "-")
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
                if not line or _INMAR_SKIP.search(line):
                    continue             
                if re.match(r"^(?:[A-Z]{2}\s+)?\d{10,11}", line):                          # Detect new row (WITH MS/NC support)                 
                    if buffer:                                                                 # Process previous buffer BEFORE overwriting
                        _inmar_try_emit(buffer, rows)
                    buffer = line
                else:                  
                    if buffer:                                                                # Continue multi-line row
                        buffer += " " + line           
            if buffer:                                                                           # flush ONLY at page end
                _inmar_try_emit(buffer, rows)
                buffer = ""
    return rows

def format_ndc(ndc):
    ndc = str(ndc).zfill(11)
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
        numbers = [p for p in parts if re.fullmatch(r"\d+\.\d+", p)]                                     # Extract numbers (unit & extended)
        unit = numbers[-2] if len(numbers) >= 2 else ""
        extended = numbers[-1] if len(numbers) >= 1 else ""      
        fpe = next((p for p in parts if p in ["F", "P", "E"]), "")                                # Extract F/P/E        
        prefix = ""                                                                                 # Extract PREFIX (GA, NC, etc.) 
        if re.fullmatch(r"[A-Z]{2}", parts[0]):
            prefix = parts[0]     
        desc = ""                                                                          # DESCRIPTION EXTRACTION (FINAL FIX)
        try:         
            temp = buffer                                                                      # Remove prefix + ndc from buffer            
            temp = re.sub(r"^[A-Z]{2}\s+", "", temp)                                                                     
            temp = re.sub(r"^\d{10,11}\s+", "", temp)                                       # remove ndc               
            temp = re.split(r"\s+[A-Z0-9]{5,}\s+\d{2}[/-]\d{2}[/-]\d{4}", temp)[0]                      # remove lot, exp, fpe and everything after
            desc = temp.strip()
        except:
            desc = ""                
        # CORRECT QTY EXTRACTION (POSITION BASED)
        qty = ""
        for i, p in enumerate(parts):
            if p in ["F", "P", "E"]:
                # next token after F/P/E is QTY
                if i + 1 < len(parts):
                    if re.fullmatch(r"\d+(\.\d+)?", parts[i + 1]):
                        qty = parts[i + 1]
                break
            # PARTIAL EXTRACTION (FINAL FIX)
            partial = ""           
            if fpe == "P":                                                   # Only for "P" rows
                for p in parts:
                    if re.fullmatch(r"\d+%", p):
                        partial = p
                        break
        # LOT EXTRACTION (FINAL FIX)
        lot = ""
        for i, p in enumerate(parts):            
            if re.fullmatch(r"\d{10,11}", p):                                           # Skip NDC (first numeric token)
                continue           
            if re.fullmatch(r"[A-Z0-9]{5,}", p) and any(c.isalpha() for c in p) and any(c.isdigit() for c in p):             # Match proper LOT pattern (like Z63W001, 1A3W001)
                lot = p
                break
        # Extract EXP
        exp = next((p for p in parts if re.match(r"\d{2}[/-]\d{2}[/-]\d{4}", p)), "")
        exp = exp.replace("/", "-") if exp else ""             
        rows.append({
           "State": prefix,
            "NDC/UPC": format_ndc(ndc) if ndc else "",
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
                    and
                    "Sub-Total" in clean_line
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
            if not any(x in rt_lower for x in ["mckesson", "cardinal", "cencora"]):
                if "mckesson" in full_text_lower or "@mckesson" in full_text_lower or "psas" in full_text_lower:
                    remit_to += " mckesson"
                elif "cardinal" in full_text_lower or "albertsons" in full_text_lower or "cvs" in full_text_lower:
                    remit_to += " cardinal"
                elif "cencora" in full_text_lower or "amerisource" in full_text_lower or "walgreens" in full_text_lower:
                    remit_to += " cencora"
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
                invoice_date = date_match.group(2).replace("/", "-")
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
    if not file.lower().endswith(".pdf"):
        continue
        # PREFIX DETAILS
        prefix_value = extract_prefix_from_filename(file)
        prefix_details = get_group_from_prefix(prefix_value)
        group_value = str(
            prefix_details.get("Group", "")
        ).strip().upper()
        pricing_value = str(
            prefix_details.get("Pricing", "")
        ).strip().upper()
        customer_type = str(
            prefix_details.get("Type of Customer", "")
        ).strip().upper()
        continue    
    pdf_path = os.path.join(PDF_DIR, file)
    # PREFIX + GROUP EXTRACTION
    prefix_value = extract_prefix_from_filename(file)
    # Get full details (dict)
    prefix_details = get_group_from_prefix(prefix_value)   
    # Extract individual values
    group_value = prefix_details["Group"]
    pricing_value = prefix_details["Pricing"]
    customer_type = prefix_details["Type of Customer"]    
    excel_path = os.path.join(OUTPUT_DIR, file.replace(".pdf", ".xlsx"))
    lines = extract_lines(pdf_path)
    vendor = detect_vendor(" ".join(lines[:50]))
    rows = []
    summary = {}
    summary_rows = []
    right_summary_rows = []
    if vendor == "PHARMALINK":
        rows = parse_pharmalink_v2(pdf_path)
    elif vendor == "INMAR":
        rows = parse_inmar(pdf_path)
        pdf_name = os.path.splitext(file)[0]
        # remit_to, invoice_date = extract_header_details(pdf_path)
        remit_to, invoice_date, customer_name = extract_header_details(pdf_path)
        # FINAL CONTRACT PRICING DECISION ENGINE (NEW FIX)
        try:
            def normalize(val):
                return re.sub(r'[^A-Z0-9]', '', str(val).upper().strip())
            prefix_clean = str(prefix_value).strip().upper()
            group_clean = str(group_value).strip().upper()
            pricing_clean = str(pricing_value).strip().upper()
            customer_clean = str(customer_name).strip().upper()
            # STEP 1: DETERMINE INDIRECT / DIRECT
            is_indirect = False
            # Rule 1: Prefix-based pricing
            if "INDIRECT" in pricing_clean:
                is_indirect = True
            elif "DIRECT" in pricing_clean:
                is_indirect = False
            # Rule 2: Customer name override (IMPORTANT)
            if customer_clean in ["MCKESSON", "CARDINAL", "CENCORA"]:
                is_indirect = True
            # Rule 3: Remit_to contains distributor + brand → INDIRECT
            rt = str(remit_to).lower()
            if any(x in rt for x in ["mckesson", "cardinal", "cencora"]) and len(rt.split()) > 1:
                is_indirect = True
            mop_value = "I" if is_indirect else "D"
            # STEP 2: BUILD OWNER NAME
            if is_indirect:
                owner_name = f"{group_clean} - {customer_clean}"
            else:
                owner_name = group_clean
            owner_name = owner_name.strip().upper()
            print(f"Contract Mode: {'INDIRECT' if is_indirect else 'DIRECT'}")
            print(f"Owner Filter: {owner_name}")
            print(f"MOP: {mop_value}")
            # STEP 3: FILTER CONTRACT PRICING
            temp_lookup = lookup_df.copy()
            temp_lookup["Owner Name"] = temp_lookup["Owner Name"].astype(str).str.upper().str.strip()
            # SMART OWNER MATCH (FIXED)
            group_key = group_clean.split()[0]   # CVS
            customer_key = customer_clean        # CARDINAL
            filtered_lookup_df = temp_lookup[
                temp_lookup["Owner Name"].str.contains(group_key, na=False) &
                temp_lookup["Owner Name"].str.contains(customer_key, na=False)
            ].copy()
            # STEP 4: APPLY MOP FILTER (CRITICAL)
            if "MOP" in temp_lookup.columns:
                filtered_lookup_df["MOP"] = filtered_lookup_df["MOP"].astype(str).str.upper().str.strip()
                filtered_lookup_df = filtered_lookup_df[
                    filtered_lookup_df["MOP"] == mop_value
                ]
            # STEP 5: DATE FILTER
            if not pd.isna(invoice_date):
                filtered_lookup_df = filtered_lookup_df[
                (pd.to_datetime(filtered_lookup_df["Start Date"], errors="coerce") <= invoice_date) &
                (pd.to_datetime(filtered_lookup_df["End Date"], errors="coerce") >= invoice_date)
            ]
            # STEP 6: FALLBACK LOGIC
            if filtered_lookup_df.empty:
                print("No exact contract → fallback to latest")
            filtered_lookup_df = temp_lookup[
                temp_lookup["Owner Name"].str.contains(group_key, na=False)
            ].copy()
            if "MOP" in temp_lookup.columns:
                    filtered_lookup_df = filtered_lookup_df[
                        filtered_lookup_df["MOP"] == mop_value
             ]
            # STEP 7: FINAL CLEANUP
            filtered_lookup_df["NDC_MATCH"] = (
                filtered_lookup_df["Product Ref Id"]
                .astype(str)
                .str.replace("-", "")
                .str.strip()
            )
            filtered_lookup_df = (
                filtered_lookup_df
                .sort_values(by="End Date", ascending=False)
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
            filtered_lookup_df = lookup_df[
                lookup_df["Owner Name"].str.contains(
                    str(group_value).strip().upper(),
                    na=False,
                    regex=False
                )
            ].copy()
            # Apply DATE FILTER
            if not pd.isna(invoice_date):
                filtered_lookup_df = filtered_lookup_df[
                    (filtered_lookup_df["Start Date"] <= invoice_date) &
                    (filtered_lookup_df["End Date"] >= invoice_date)
                ]
            # Fallback
            if filtered_lookup_df.empty:
                print("No valid contract for date → using latest available")
                filtered_lookup_df = lookup_df[
                    lookup_df["Owner Name"].str.contains(
                        str(group_value).strip().upper(),
                        na=False,
                        regex=False
                    )
                ].copy()
        # COMMON CLEANUP (VERY IMPORTANT)
        filtered_lookup_df["NDC_MATCH"] = (
            filtered_lookup_df["Product Ref Id"]
            .astype(str)
            .str.replace("-", "")
            .str.strip()
        )
        filtered_lookup_df = filtered_lookup_df.sort_values(
            by=["End Date"], ascending=False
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
# CUSTOMER BASED PROCESSING
if customer_name == "CENCORA":
    print("Running CENCORA logic")
    current_sales_df = cencora_df
    filtered_lookup_df = lookup_df[
        lookup_df["Owner Name"]
        .astype(str)
        .str.upper()
        .str.contains(
            "CENCORA",
            na=False
        )
    ].copy()
elif customer_name == "CARDINAL":
    print("Running CARDINAL logic")
    current_sales_df = cardinal_df
    filtered_lookup_df = lookup_df[
        lookup_df["Owner Name"]
        .astype(str)
        .str.upper()
        .str.contains(
            "CARDINAL",
            na=False
        )
    ].copy()
elif customer_name == "MCKESSON":
    print("Running MCKESSON logic")
    current_sales_df = mck_df
    filtered_lookup_df = lookup_df[
        lookup_df["Owner Name"]
        .astype(str)
        .str.upper()
        .str.contains(
            "MCKESSON",
            na=False
        )
    ].copy()
else:
    print("Running GENERAL logic")
    current_sales_df = sales_df
    filtered_lookup_df = lookup_df.copy()
    # output_folder = GENERAL_OUTPUT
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
    df["NDC_MATCH"] = df["NDC/UPC"].astype(str).str.replace("-", "").str.strip()
    filtered_lookup_df["NDC_MATCH"] = (
        filtered_lookup_df["Product Ref Id"]
        .astype(str)
        .str.replace("-", "")
        .str.strip()
    )
    standard_df["NDC_MATCH"] = (
        standard_df["NDC"]
        .astype(str)
        .str.replace("-", "")
        .str.strip()
    )
    # lookup_df["NDC_MATCH"] = lookup_df["Product Ref Id"].astype(str).str.strip()
    standard_df["NDC_MATCH"] = (
    standard_df["NDC"]
    .astype(str)
    .str.replace("-", "")
    .str.strip()
    )
    standard_df = standard_df.drop_duplicates(subset=["NDC_MATCH"], keep="first")
    # REMOVE DUPLICATES
    filtered_lookup_df = filtered_lookup_df.sort_values(by=["End Date"], ascending=False).drop_duplicates(subset=["NDC_MATCH"], keep="first")
    if "Price" not in filtered_lookup_df.columns:
         raise Exception("'Price' column not found in lookup file")
    # MERGE
    df = df.merge(
        filtered_lookup_df[["NDC_MATCH", "Price"]],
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
    df["Contract Price"] = pd.to_numeric(df["Contract Price"], errors="coerce")
    df["Standard Price"] = pd.to_numeric(df["Standard Price"], errors="coerce")
    # FINAL PRICE (priority: Contract → Standard)
    df["Unit Price approved by Lifestar"] = df["Contract Price"].combine_first(df["Standard Price"])
    # COMMENTS
    df["Customer Comments"] = ""
    df.loc[
        df["Contract Price"].isna() & df["Standard Price"].notna(),
        "Customer Comments"
    ] = "Standard pricing given"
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
        )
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
        ] = "Standard pricing given"
    except Exception as e:
        print("Standard fallback override failed:", e)
    # DOSAGE STRUCTURE FIX (NO EXTRA COLUMN)
    try:       
        df["NDC_MATCH"] = df["NDC/UPC"].astype(str).str.strip()                              # Create key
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
    ] = "Standard pricing given"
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
        df["Amount approved by Lifestar"] = (                                           # Calculate Amount (ROUND to 2 decimal places — change if needed)
            df["Unit Price approved by Lifestar_num"] * df["Quantity_num"]
        ).round(2)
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
                if "UNIT COST" in df.columns:                                                    # Handle UNIT COST (INMAR) / UNIT PRICE (PHARMALINK)
                    df["UnitCost_num"] = pd.to_numeric(df["UNIT COST"], errors="coerce")
                elif "UNIT_PRICE" in df.columns:
                    df["UnitCost_num"] = pd.to_numeric(df["UNIT_PRICE"], errors="coerce")
                else:
                    df["UnitCost_num"] = 0           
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
                    if "UNIT COST" in df.columns:                                              # Handle UNIT COST (INMAR) / UNIT PRICE (PHARMALINK)
                        df["UnitCost_num"] = pd.to_numeric(df["UNIT COST"], errors="coerce")
                    elif "UNIT_PRICE" in df.columns:
                        df["UnitCost_num"] = pd.to_numeric(df["UNIT_PRICE"], errors="coerce")
                    else:
                        df["UnitCost_num"] = 0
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
        # DEBUG
        matches = set(df["Concatenate"]).intersection(set(sales_df["key"]))
        # Merge (VLOOKUP replacement)
        df = df.merge(
            sales_df[["key", "SAP Expiry Date"]],
            left_on="Concatenate",
            right_on="key",
            how="left"
        )
        df.drop(columns=["key"], inplace=True, errors="ignore")
        # Fill blanks
        df["SAP Expiry Date"] = df["SAP Expiry Date"].fillna("")
        df["SAP Expiry Date"] = pd.to_datetime(
        df["SAP Expiry Date"], errors="coerce"
         ).dt.strftime("%m-%d-%Y")
        # DATE CHECK (SAP vs PDF EXPIRY)
        try:
            # Convert both columns to datetime
            df["SAP_Date"] = pd.to_datetime(df["SAP Expiry Date"], errors="coerce")
            df["PDF_Date"] = pd.to_datetime(df["EXP.DATE"], errors="coerce")
            # Compare dates
            df["Date Check"] = df["SAP_Date"] == df["PDF_Date"]
            # DATE CHECK VALIDATION → CUSTOMER COMMENTS
            try:
                # Normalize Date Check values (handle TRUE/FALSE/string)
                df["Date Check"] = df["Date Check"].astype(str).str.upper()

                df.loc[
                    df["Date Check"] == "FALSE",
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
                    (date_check_col == "#N/A")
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
            except Exception as e:
                print("Final Missing/Invalid Lot logic failed:", e)            
        except Exception as e:
           print("Date Check failed:", e)                        
        # 6 MONTH & 12 MONTH EXPIRY CHECK (FINAL CORRECT LOGIC)
        try:
            inv_date_obj = pd.to_datetime(invoice_date, errors="coerce")
            if isinstance(inv_date_obj, pd.Series):
                inv_date_obj = inv_date_obj.iloc[0]
            def calculate_expiry(row):
                try:
                    exp_date = pd.to_datetime(row["EXP.DATE"], errors="coerce")
                    if pd.isna(exp_date) or pd.isna(inv_date_obj):
                        return pd.Series([None, None])
                    # FIXED (matches manual)
                    six_value = ((inv_date_obj + timedelta(days=180)) - exp_date).days
                    # 12 MONTH stays same (your logic already correct)
                    twelve_value = -((exp_date - (inv_date_obj - timedelta(days=365))).days)
                    return pd.Series([six_value, twelve_value])
                except:
                    return pd.Series([None, None])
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
            mask_6_negative, # & (~already_denied),
            "Customer Comments"
        ] = "Denied : Outside of Return Policy - more than 6 months to expiry date"        
        # Apply 12 month rule
        df.loc[
            mask_12_positive, # & (~already_denied),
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
        df["Concatenate"] = (
            df["NDC/UPC"] + df["LOT#"]
        )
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
                        df[column_name] = (
                            df["MATCH_KEY"]
                            .map(sales_map)
                            .fillna(0)
                        )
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
        # SHORT DATED SALES (OTB Sales)  ALWAYS RUNS NOW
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
            try:
                cold_df_copy = cold_df.copy()
                # Clean PDF NDC
                df["NDC_MATCH"] = df["NDC/UPC"].astype(str).str.strip()
                # Detect value column (auto)
                value_col = None
                for col in cold_df_copy.columns:
                    if col != "NDC_MATCH":
                        value_col = col
                        break
                if not value_col:
                    print("No value column found in Cold Storage file")
                    df["Cold Storage"] = ""
                else:
                    # Convert to numeric if needed
                    cold_df_copy[value_col] = pd.to_numeric(
                        cold_df_copy[value_col], errors="coerce"
                    ).fillna(0)
                    # Create mapping (NDC → value)
                    cold_map = dict(zip(
                        cold_df_copy["NDC_MATCH"],
                        cold_df_copy[value_col]
                    ))
                    # Apply mapping
                    df["Cold Storage"] = df["NDC_MATCH"].map(cold_map).fillna("")
                # POSITION COLUMN (AFTER SHORT DATED)
                cols = list(df.columns)
                if "Cold Storage" in cols:
                    cols.remove("Cold Storage")
                    if "OTB" in cols:
                        idx = cols.index("OTB Sales")
                        cols.insert(idx + 1, "Cold Storage")
                    else:
                        cols.append("Cold Storage")
                    df = df[cols]
            except Exception as e:
                print(" Cold Storage failed:", e)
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
            except Exception as e:
                print("Cold Storage failed:", e)                         
        except Exception as e:
            print("McKesson Sales Verification failed    :", e)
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
# REMOVE PARSE-LEVEL DUPLICATES (SMART)
try:
    before = len(df)
    # Normalize key columns (avoid hidden duplicates)
    df["NDC/UPC"] = df["NDC/UPC"].astype(str).str.strip()
    df["LOT#"] = df["LOT#"].astype(str).str.strip()
    df["EXP.DATE"] = df["EXP.DATE"].astype(str).str.strip()
    # Define true row identity (excluding calculated fields)
    base_cols = [
        "NDC/UPC",
        "LOT#",
        "EXP.DATE",
        "QTY",
        "PARTIAL",
        "UNIT COST" if "UNIT COST" in df.columns else "UNIT_PRICE",
        "EXTENDED COST" if "EXTENDED COST" in df.columns else "EXTENDED_PRICE"
    ]
    base_cols = [col for col in base_cols if col in df.columns]
    df = df.drop_duplicates(keep="first")    
    after = len(df)
except Exception as e:
    print("Smart duplicate removal failed:", e)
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
# CREATE PDF_ROW_ID IF MISSING
if "PDF_ROW_ID" not in df.columns:
    df["PDF_ROW_ID"] = range(1, len(df) + 1)
print("PDF_ROW_ID column created")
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
).dt.strftime("%m-%d-%Y")
# COLD STORAGE (EXACT NDC MATCH - NO FORMAT CHANGE)
try:
    cold_df_copy = cold_df.copy()
    # Clean ONLY spaces (no formatting change)
    cold_df_copy["NDC_MATCH"] = cold_df_copy["NDC_MATCH"].astype(str).str.strip()
    # Create set for fast lookup
    cold_ndc_set = set(cold_df_copy["NDC_MATCH"])
    # Clean PDF NDC (NO formatting change)
    df["NDC_MATCH"] = df["NDC/UPC"].astype(str).str.strip()
    # Exact match → return same NDC from excel
    df["Cold Storage"] = df["NDC_MATCH"].apply(
        lambda x: x if x in cold_ndc_set else ""
    )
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
# FINAL FIX → COLD STORAGE CUSTOMER COMMENTS (LAST STEP)
try:
    # Recreate match safely (NO format change)
    df["NDC_MATCH"] = df["NDC/UPC"].astype(str).str.strip()
    cold_ndc_set = set(cold_df["NDC_MATCH"].astype(str).str.strip())
       # Condition mask
    mask = df["NDC_MATCH"].isin(cold_ndc_set)
    # Apply FINAL rule (override everything)
    df.loc[mask, "Customer Comments"] = "Denied: Cold storage items not accepted as per return policy"
    # NEW FIX → Set Unit Price = 0
    df.loc[mask, "Unit Price approved by Lifestar"] = 0
    # Cleanup
    df.drop(columns=["NDC_MATCH"], inplace=True, errors="ignore")
except Exception as e:
    print("FINAL Cold Storage Comment failed:", e)    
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
    (df["NDC/UPC"].astype(str).str.contains("Standard pricing given", case=False))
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
# TOTAL ROW BEFORE SUMMARY
try:
    # Columns you want totals for
    total_columns = [
        "QTY",
        "UNIT COST",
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
    # Add totals dynamically
    for col in total_columns:
        if col in df.columns:
            total_row[col] = round(df[col].sum(), 2)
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
# CREATE BLANK ROWS
blank_rows = pd.DataFrame([{col: "" for col in df.columns} for _ in range(4)])
# GET SUMMARY DATA
summary_data, _ = extract_inmar_summary(pdf_path)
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
    approved_total = round(
        approved_series.loc[
            final_mask
        ].sum(),
        2
    )
    print(
        "FINAL Approved Total:",
        approved_total
    )
    # UPDATE RIGHT SUMMARY
    for row in right_summary_rows:
        description = str(
            row.get("DESCRIPTION", "")
        ).strip()
        if (
            "Sub-Total Rx Piece Processed Value"
            in description
            or
            "Sub-Total Rx Regular Piece Processed Value"
            in description
        ):
            row[
                "Amount approved by Lifestar"
            ] = approved_total
            print(
                "Updated Summary:",
                approved_total
            )
except Exception as e:
    print(
        "Final summary calculation failed:",
        e
    )
# BUILD PROPERLY ALIGNED SUMMARY
aligned_rows = []
for row in summary_data:
    new_row = {col: "" for col in df.columns}
    desc = row.get("DESCRIPTION", "")
    amt = row.get("EXTENDED COST", "")
    # LEFT SIDE (B → E)
    new_row["NDC/UPC"] = desc           # Column B
    new_row["EXP.DATE"] = amt           # Column E
    # RIGHT SIDE (L → O)
    new_row["Quantity"] = desc          # Column L
    new_row["Denied"] = amt             # Column O
     # IMPORTANT FIX → PRESERVE EXPIRY COLUMNS STRUCTURE
    if "6 Months Expiry Check (this should be positive)" in df.columns:
        new_row["6 Months Expiry Check (this should be positive)"] = ""
    if "12 months Expiry Check (this should be negative)" in df.columns:
        new_row["12 months Expiry Check (this should be negative)"] = ""
    aligned_rows.append(new_row)
aligned_summary_df = pd.DataFrame(aligned_rows)
# FINAL CONCAT (CORRECT ORDER)
df = pd.concat([df, blank_rows, aligned_summary_df], ignore_index=True)
# APPLY #N/A ONLY TO VALID DATA ROWS
cols_to_fix = [
    "SAP Expiry Date",
    "Date Check",
    "6 Months Expiry Check (this should be positive)",
    "12 months Expiry Check (this should be negative)",
    "General Sales Verification",
    "Mckesson Sales Verification",
    "OTB Sales",
    "Cold Storage"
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
    "Lifestar vs Customer",
    "Total Approved vs Claimed",
    "Concatenate",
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
final_columns = [col for col in final_columns if col in df.columns]
df = df[final_columns]
try:
    # Ensure column exists
    if "Customer Comments" not in df.columns:
        df["Customer Comments"] = ""
    df["Customer Comments"] = df["Customer Comments"].fillna("").astype(str)
    # STEP 1: STRONG ITEM ROW CHECK (NDC must be numeric-like)
    is_item_row = df["NDC/UPC"].astype(str).str.match(r"^\d{5}-\d{3}-\d{2}$")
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
    # STEP 3: ONLY BLANK COMMENTS 
    is_comment_blank = df["Customer Comments"].str.strip() == ""
    # STEP 4: APPLY ONLY TO REAL ITEM ROWS
    df.loc[
        is_item_row & (~is_summary_row) & is_comment_blank,
        "Customer Comments"
    ] = f"{group_value} pricing given"
    # STEP 5: FORCE CLEAN SUMMARY ROWS (IMPORTANT FIX)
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
            df["NDC/UPC"].astype(str).str.match(r"^\d{5}-\d{3}-\d{2}")
        )
        # Convert ONLY product rows (CRITICAL FIX)
        for col in sales_cols:
            df.loc[valid_rows, col] = pd.to_numeric(
                df.loc[valid_rows, col], errors="coerce"
            ).fillna(0)
        # VALID ROWS ONLY (STRICT FILTER)
        valid_rows = (
            df["NDC/UPC"].notna() &
            df["NDC/UPC"].astype(str).str.match(r"^\d{5}-\d{3}-\d{2}")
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
            df["NDC/UPC"].astype(str).str.match(r"^\d{5}-\d{3}-\d{2}")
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
# Save dataframe starting from row 2 (leave row 1 for header)
df.to_excel(excel_path, index=False, startrow=1)
wb = load_workbook(excel_path)
ws = wb.active
# HEADER VALUES (ROW 1)
ws["B1"] = pdf_name
ws["C1"] = customer_name
ws["D1"] = invoice_date
# Date calculations
try:
    if invoice_date:
        inv_date_obj = datetime.strptime(invoice_date, "%m-%d-%Y")
        #WU1 → +180 days
        ws["W1"] = (inv_date_obj + timedelta(days=180)).strftime("%m-%d-%Y")
        # X1 → -365 days
        ws["X1"] = (inv_date_obj - timedelta(days=365)).strftime("%m-%d-%Y")
except Exception as e:
    print("Date calculation failed:", e)
# HEADER STYLE (NOW ROW 2 because row 1 is metadata)
header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
header_font = Font(bold=True, color="FFFFFF")
header_align = Alignment(horizontal="center", vertical="center")

thin_border = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin")
    )
# Apply style to ACTUAL table header (row 2 now)
for cell in ws[2]:
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = header_align
    cell.border = thin_border
wb.save(excel_path)
print(f"Saved with metadata header: {excel_path}")