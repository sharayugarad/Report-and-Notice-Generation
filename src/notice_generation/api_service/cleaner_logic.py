import pandas as pd
import re
import json
import io
from io import BytesIO
import zipfile
from typing import List
from email_validator import validate_email
import phonenumbers

# -----------------------------
# LOAD INPUT & VALIDATE COLUMNS
# -----------------------------

REQUIRED_COLUMNS = [
    'First Name', 'Last Name', 'Phone', 'Email', 
    'Street', 'City', 'State Data', 'Zip Code'
]

def normalize_col(col):
    # Lowercase, remove non-alphanum
    return re.sub(r'[^a-z0-9]', '', col.lower())

def auto_rename_columns(df):
    # Map normalized actual → original name
    actual_cols = {normalize_col(col): col for col in df.columns}

    # Map normalized required → desired name
    desired_cols = {normalize_col(req): req for req in REQUIRED_COLUMNS}

    rename_map = {}
    for norm_required, final_name in desired_cols.items():
        if norm_required in actual_cols:
            rename_map[actual_cols[norm_required]] = final_name

    df = df.rename(columns=rename_map)
    return df

# -------------------------------
# CLEANING & VALIDATION FUNCTIONS
# -------------------------------

# FIRST NAME
def clean_first_name(name):
    if not isinstance(name, str):
        return "", "Missing First Name"

    name = name.strip().title()

    # Remove any character that's not letter, space, apostrophe, or hyphen
    name = re.sub(r"[^A-Za-z\s'-]", "", name)

    # Normalize multiple spaces
    name = re.sub(r"\s+", " ", name).strip()

    if len(name) < 2:
        return name, "First Name too short"

    return name, ""

# LAST NAME
def clean_last_name(name):
    if not isinstance(name, str):
        return "", "Missing Last Name"

    name = name.strip().title()

    # Remove any character that's not letter, space, apostrophe, hyphen, or slash
    name = re.sub(r"[^A-Za-z\s'/\-]", "", name)

    # Normalize multiple spaces
    name = re.sub(r"\s+", " ", name).strip()

    if len(name) < 2:
        return name, "Last Name too short"

    return name, ""

# PHONE NUMBER
def format_phone(phone):
    # Extract all digits from the input
    digits = re.findall(r'\d+', str(phone))
    number = ''.join(digits)

    # Focus only on the first 11 digits (in case extra digits exist)
    if len(number) > 11:
        number = number[:11]

    # Remove leading '1' if it's a US country code
    if len(number) == 11 and number.startswith('1'):
        number = number[1:]

    # Now validate a 10-digit number
    if len(number) == 10:
        try:
            parsed = phonenumbers.parse(f"+1{number}", "US")
            if phonenumbers.is_valid_number(parsed):
                formatted = phonenumbers.format_number(
                    parsed, phonenumbers.PhoneNumberFormat.NATIONAL
                )
                return formatted, ""
        except Exception as e:
            return number, f"Phone parsing error: {e}"

    return number, "Invalid Phone"

# EMAIL-ID    
def validate_email_address(email):
    # Handle None/NaN/empty safely
    if email is None:
        return "", "Missing Email"
    # If it's a pandas NaN, treat as missing
    try:
        import pandas as pd  # safe; already imported at top
        if pd.isna(email):
            return "", "Missing Email"
    except Exception:
        pass

    # Coerce to string
    if not isinstance(email, str):
        email = str(email)

    email = email.strip().lower()
    if email == "":
        return "", "Missing Email"

    # Simple but effective regex for format check
    import re
    if re.match(r"^[^@\s]+@[^@\s]+\.[a-zA-Z0-9]{2,}$", email):
        return email, ""
    else:
        return email, "Invalid Email Format"


# STREET
def clean_street(street):
    # Handle None/NaN safely
    if street is None:
        return "", "Missing Street"
    try:
        import pandas as pd
        if pd.isna(street):
            return "", "Missing Street"
    except Exception:
        pass

    if not isinstance(street, str):
        street = str(street)

    street = street.strip().title()
    if street == "":
        return "", "Missing Street"

    import re
    if re.match(r"^\d+$", street):
        return street, "Street is only numbers"
    if re.search(r"@|\b(com|org|net)\b", street):
        return street, "Street contains email or URL"
    return street, ""


# ZIP CODE
def clean_zip(zipcode):
    zipcode = re.sub(r'\D', '', zipcode)[:5]
    if len(zipcode) != 5:
        return zipcode, "Invalid ZIP Code"
    return zipcode.zfill(5), ""

# FLATTEN NESTED DATA
def flatten_nested_json(df):
    """Guarantees all nested fields are extracted"""
    # Convert entire dataframe to dict records
    records = df.to_dict('records')
    
    # Fully normalize with all possible fields
    flattened = pd.json_normalize(
        records,
        sep='_',
        max_level=10
    )
    
    # Identify which columns were actually flattened
    original_cols = set(df.columns)
    new_cols = [c for c in flattened.columns if c not in original_cols]
    
    return flattened, new_cols

# -----------------------------------------------------
# APPLY CLEANING & VALIDATION FUNCTIONS AND FLAG ERRORS
# -----------------------------------------------------

def process_data(df, reference_df):

    # Automatically flatten all nested fields
    df, flattened_cols = flatten_nested_json(df)
    print(f"Flattened these columns: {flattened_cols}")

    # Rename Zoho lookup columns to consistent naming
    df.rename(columns={
        'City (from ZIP)':     'City (from ZIP Code)',
        'State-ID (from ZIP)': 'State-ID (from ZIP Code)',
    }, inplace=True)

    # Ensure ZIP column exists in reference for lookup
    if 'Zip Code' not in reference_df.columns:
        raise ValueError("Reference ZIP file must contain 'Zip Code' column.")

    # DETERMINE WHICH LOCATION COLUMNS ARE ACTUALLY AVAILABLE
    available_location_cols = ['CITY', 'STATE ID', 'STATE NAME']
    
    # STANDARDIZE ZIP CODES IN BOTH DATAFRAMES
    df['Zip Code'] = df['Zip Code'].astype(str).str.zfill(5).str.strip().str[:5]
    reference_df['Zip Code'] = reference_df['Zip Code'].astype(str).str.zfill(5).str.strip().str[:5]

    # CREATE LOOKUP FROM ZIP TO CITY/STATE
    # uszips.xlsx has columns: Zip Code, City, State Data (abbreviation e.g. "NY")
    zip_lookup = reference_df.set_index('Zip Code')[['City', 'State Data']].to_dict(orient='index')
    
    cleaned_rows = []
    flagged_rows = []

    for index, row in df.iterrows():
        # print(f"Processing row {index+1}/{len(df)}", flush=True)

        errors = []
        cleaned = row.copy()

        # FIRST NAME
        cleaned_fname, err = clean_first_name(row['First Name'])
        cleaned['First Name'] = cleaned_fname
        if err: errors.append(err)

        # LAST NAME
        cleaned_lname, err = clean_last_name(row['Last Name'])
        cleaned['Last Name'] = cleaned_lname
        if err: errors.append(err)

        # FIRST NAME != LAST NAME
        fn = (cleaned.get('First Name') or "").strip().lower()
        ln = (cleaned.get('Last Name') or "").strip().lower()
        if fn and ln and fn == ln:
            errors.append("First Name equals Last Name")

        # PHONE
        formatted_phone, err = format_phone(row['Phone'])
        cleaned['Phone'] = formatted_phone
        if err: errors.append(err)

        # EMAIL
        valid_email, err = validate_email_address(row['Email'])
        cleaned['Email'] = valid_email
        if err: errors.append(err)
        
        # REMOVE ANY ROW WITH @ZLK.COM
        if valid_email and valid_email.lower().endswith("@zlk.com"):
            print(f"Skipping row {index+1}: email is internal domain {valid_email}", flush=True)
            continue  # 🚨 row is dropped completely
        
        # STREET
        cleaned_street, err = clean_street(row['Street'])
        cleaned['Street'] = cleaned_street
        if err: errors.append(err)

        # ZIP
        cleaned_zip, err = clean_zip(row['Zip Code'])
        cleaned['ZIP Code'] = cleaned_zip
        if err: errors.append(err)

        # USE ZIP CODE TO CREATE NEW COLUMNS: CITY (FROM ZIP CODE), STATE (FROM ZIP CODE) & STATE-ID (FROM ZIP CODE)
        lookup_data = zip_lookup.get(cleaned_zip, {})
        if not lookup_data:
            errors.append(f"ZIP not found in reference: {cleaned_zip}")

        # ZIP-lookup fields (kept in output)
        _city_zip  = lookup_data.get('City', '')
        _state_zip = lookup_data.get('State Data', '')
        cleaned['City (from ZIP Code)'] = _city_zip
        cleaned['State-ID (from ZIP Code)'] = _state_zip

        # Build Full Address from Street + ZIP-lookup fields
        addr_parts = [cleaned_street, _city_zip,
                      f"{_state_zip} {cleaned_zip}".strip()]
        cleaned['Full Address'] = ", ".join(p for p in addr_parts if p)

        # FINAL DECISION
        if errors:
            cleaned['Validation Errors'] = "; ".join(errors)
            flagged_rows.append(cleaned)
        else:
            cleaned_rows.append(cleaned)

    clean_df = pd.DataFrame(cleaned_rows)
    flagged_df = pd.DataFrame(flagged_rows)

    # Ensure the ZIP-lookup columns exist (they are used in Full Address
    # but we also keep them as standalone columns in the cleaned output)
    for _df in [clean_df, flagged_df]:
        if not _df.empty:
            if 'City (from ZIP Code)' not in _df.columns:
                _df['City (from ZIP Code)'] = ""
            if 'State-ID (from ZIP Code)' not in _df.columns:
                _df['State-ID (from ZIP Code)'] = ""

    # Drop columns that are no longer needed in the output
    cols_to_drop = [
        'State (from ZIP Code)',        # Redundant with State-ID (from ZIP Code)
        'Zip Code',                     # Original Zoho zip (replaced by cleaned 'ZIP Code')
        'State Data_id',                # JSON flattening artifact
    ]
    for _df in [clean_df, flagged_df]:
        _df.drop(columns=[c for c in cols_to_drop if c in _df.columns],
                 inplace=True, errors='ignore')

    # Define column order
    column_order = [
        "First Name",
        "Last Name",
        "Email",
        "Phone",
        "Lead_Status",
        "Review_Status",
        "Unique_Data",
        "Street",
        "City",
        "State",
        "State Data",
        "City (from ZIP Code)",
        "State-ID (from ZIP Code)",
        "ZIP Code",
        "Full Address",
    ]
    
    # Reorder columns for clean_df
    if not clean_df.empty:
        # Get columns that exist in both column_order and clean_df
        ordered_cols = [col for col in column_order if col in clean_df.columns]
        # Get any remaining columns not in column_order
        remaining_cols = [col for col in clean_df.columns if col not in column_order]
        # Combine them
        final_order = ordered_cols + remaining_cols
        clean_df = clean_df[final_order]
    
    # Reorder columns for flagged_df (including "Validation Errors")
    if not flagged_df.empty:
        ordered_cols = [col for col in column_order if col in flagged_df.columns]
        remaining_cols = [col for col in flagged_df.columns if col not in column_order]
        final_order = ordered_cols + remaining_cols
        flagged_df = flagged_df[final_order]

    return clean_df, flagged_df


# -------------------------
# SAVE TO EXCEL - IN-MEMORY
# -------------------------
def save_to_excel_bytes(clean_df, flagged_df):
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        clean_df.to_excel(writer, index=False, sheet_name='CleanedData')
        flagged_df.to_excel(writer, index=False, sheet_name='FlaggedData')
    output.seek(0)
    return output

# ------------------------------------------------------------------
# SANITIZE ILLEGAL XML CHARACTERS FOR OPENPYXL
# ------------------------------------------------------------------
_ILLEGAL_XML_RE = re.compile(
    r'[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]'
)

def _sanitize_for_excel(df: pd.DataFrame) -> pd.DataFrame:
    """Remove control characters that are illegal in XML/xlsx."""
    df = df.copy()
    for col in df.select_dtypes(include=["object", "string"]).columns:
        df[col] = df[col].astype(str).apply(lambda v: _ILLEGAL_XML_RE.sub("", v) if isinstance(v, str) else v)
    return df

# ------------------------------------------------------------------
# CREATE ZIP FILE (IN-MEMORY CONTAINING RAW AND CLEANED EXCEL FILES)
# ------------------------------------------------------------------
def _reorder_raw_columns(df_raw: pd.DataFrame) -> pd.DataFrame:
    """Reorder and filter raw DataFrame columns to match the report layout."""
    raw_column_order = [
        "First Name",
        "Last Name",
        "Email",
        "Phone",
        "Lead_Status",
        "Unique_Data",
        "Street",
        "City",
        "State",
        "State Data",
        "City (from ZIP Code)",
        "State-ID (from ZIP Code)",
        "Zip Code",
        "Full Address",
    ]
    ordered = [c for c in raw_column_order if c in df_raw.columns]
    remaining = [c for c in df_raw.columns if c not in raw_column_order]
    return df_raw[ordered + remaining]


def create_zip_bytes(df_raw: pd.DataFrame, clean_df: pd.DataFrame, flagged_df: pd.DataFrame, campaign_name: str):
    """Creates an in-memory ZIP containing raw and cleaned Excel files."""

    # Sanitize all DataFrames to remove illegal XML characters
    df_raw = _sanitize_for_excel(df_raw)
    clean_df = _sanitize_for_excel(clean_df)
    flagged_df = _sanitize_for_excel(flagged_df)

    # Reorder raw columns to match report layout
    df_raw = _reorder_raw_columns(df_raw)

    # Buffers for Excel files
    raw_buffer = io.BytesIO()
    clean_buffer = io.BytesIO()

    # RAW FILE: SINGLE SHEET
    with pd.ExcelWriter(raw_buffer, engine='openpyxl') as writer:
        df_raw.to_excel(writer, index=False, sheet_name="RawData")
    raw_buffer.seek(0)

    # CLEANED FILE: TWO SHEETS
    with pd.ExcelWriter(clean_buffer, engine='openpyxl') as writer:
        clean_df.to_excel(writer, index=False, sheet_name="CleanedData")
        flagged_df.to_excel(writer, index=False, sheet_name="FlaggedData")
    clean_buffer.seek(0)

    # Create ZIP in memory
    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, 'w') as zipf:
        zipf.writestr(f"raw_{campaign_name.lower()}.xlsx", raw_buffer.read())
        zipf.writestr(f"cleaned_{campaign_name.lower()}.xlsx", clean_buffer.read())
    zip_buffer.seek(0)

    return zip_buffer