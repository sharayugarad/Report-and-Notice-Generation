import streamlit as st
import os
import pandas as pd
import requests
import re
import time
import phonenumbers
from email_validator import validate_email, EmailNotValidError
from io import BytesIO
import zipfile
import tempfile
from collections.abc import MutableMapping


# ---------------------------------
# LOADING THE ENVIRONMENT VARIABLES
# ---------------------------------
import sys
from pathlib import Path

# Add src/ to Python path for config import
_src_dir = str(Path(__file__).resolve().parents[2])
if _src_dir not in sys.path:
    sys.path.insert(0, _src_dir)

# Load secrets from centralized config (replaces load_dotenv)
from notice_generation.config import load_secrets

# -----------
# SETUP PATHS
# -----------
# INPUT_DIR = "single_file_folder"
OUTPUT_DIR = "cleaned_reports"
REFERENCE_FILE = r"C:\Users\Morris\CodeLab\notice_generation\zipcode_reference\uszips.xlsx"
RAW_FILE_NAME = "raw_zoho_data.xlsx"
CLEANED_FILE_NAME = "cleaned_zoho_data.xlsx"
# os.makedirs(INPUT_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

# ----------------------
# ZOHO API CONFIGURATION
# ----------------------

CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")
REFRESH_TOKEN = os.getenv("REFRESH_TOKEN")

def get_access_token():
    url = "https://accounts.zoho.com/oauth/v2/token"
    params = {
        "refresh_token": REFRESH_TOKEN,
        "client_id": CLIENT_ID,
        "client_secret": CLIENT_SECRET,
        "grant_type": "refresh_token"
    }
    response = requests.post(url, params=params)
    response.raise_for_status()
    response_data = response.json()
    return response_data["access_token"]

def run_coql_query(access_token, query):
    url = "https://www.zohoapis.com/crm/v2/coql"
    headers = {
        "Authorization": f"Bearer {access_token}",
        "Content-Type": "application/json"
    }
    payload = { "select_query": query.strip() }

    response = requests.post(url, headers=headers, json=payload)
    print(response)

    # response.raise_for_status()
    return response.json().get("data", [])

def save_raw_data_to_excel(data):
    if not data:
        return None
    df = pd.DataFrame(data)
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False)
    output.seek(0)
    return output

def escape_coql_string(s):
    return s.replace("\\", "\\\\").replace("'", "\\'")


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

def load_input_data(file_path):
    try:
        df = pd.read_excel(file_path, dtype=str)
        df.columns = df.columns.str.strip()  # Remove any leading/trailing spaces in headers
    except Exception as e:
        raise RuntimeError(f"Failed to load input Excel file: {e}")

    # Check for missing required columns
    missing_cols = [col for col in REQUIRED_COLUMNS if col not in df.columns]
    if missing_cols:
        raise ValueError(f"Missing required columns in input file: {missing_cols}")

    # Ensure 'State' column (full name) exists
    if 'State' not in df.columns:
        df['State'] = ""

    # Fill NaN or blank cells with empty strings
    df = df.fillna("").astype(str)

    # Trim spaces in all string fields
    df = df.apply(lambda x: x.strip() if isinstance(x, str) else x)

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
    email = email.strip().lower()
    # Simple but effective regex for format check
    if re.match(r"^[^@\s]+@[^@\s]+\.[a-zA-Z0-9]{2,}$", email):
        return email, ""
    else:
        return email, "Invalid Email Format"

# STREET
def clean_street(street):
    street = street.strip().title()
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

# ----------------------------
# APPLY CLEANING & FLAG ERRORS
# ----------------------------

def process_rows(df, reference_df):
    # Print the complete structure of the first record
    import json
    print("Full structure of first record:")
    print(json.dumps(df.iloc[0].to_dict(), indent=2))

    # Automatically flatten all nested fields
    df, flattened_cols = flatten_nested_json(df)

    print(f"Flattened these columns: {flattened_cols}")

    # ✅ # Create lookup from ZIP to city/state/state abbreviation
    zip_lookup = reference_df.set_index('Zip Code')[['City', 'State Data', 'State']].to_dict(orient='index')
    
    cleaned_rows = []
    flagged_rows = []

    for index, row in df.iterrows():
        # if index % 500 == 0:
        #     print(f"Processing row {index}/{len(df)}")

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

        # PHONE
        formatted_phone, err = format_phone(row['Phone'])
        cleaned['Phone'] = formatted_phone
        if err: errors.append(err)

        # EMAIL
        valid_email, err = validate_email_address(row['Email'])
        cleaned['Email'] = valid_email
        if err: errors.append(err)

        # STREET
        cleaned_street, err = clean_street(row['Street'])
        cleaned['Street'] = cleaned_street
        if err: errors.append(err)

        # ZIP
        cleaned_zip, err = clean_zip(row['Zip Code'])
        cleaned['Zip Code'] = cleaned_zip
        if err: errors.append(err)

        # Use ZIP Code to create new columns: CITY (from ZIP Code), STATE (from ZIP Code) & STATE-ID (from ZIP Code)
        def fill_location_from_zip(zip_code, zip_lookup):
            if zip_code in zip_lookup:
                data = zip_lookup[zip_code]
                return data['City'], data['State Data'], data['State'], ""
            else:
                return "", "", "", f"ZIP not found in reference: {zip_code}"

        zip_city, zip_abbr, zip_state, location_err = fill_location_from_zip(cleaned_zip, zip_lookup)

        cleaned['City (from ZIP Code)'] = zip_city
        cleaned['State-ID (from ZIP Code)'] = zip_abbr
        cleaned['State (from ZIP Code)'] = zip_state


        if location_err: errors.append(location_err)

        # Final Decision
        if errors:
            cleaned['Validation Errors'] = "; ".join(errors)
            flagged_rows.append(cleaned)
        else:
            cleaned_rows.append(cleaned)

    clean_df = pd.DataFrame(cleaned_rows)
    flagged_df = pd.DataFrame(flagged_rows)

    return clean_df, flagged_df

# ----------------------------
# EXPORT CLEANED DATA TO EXCEL
# ----------------------------

def save_to_excel(clean_df, flagged_df, output_file):
    try:
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            clean_df.to_excel(writer, index=False, sheet_name='CleanedData')
            flagged_df.to_excel(writer, index=False, sheet_name='FlaggedData')
        print(f"✅ Cleaned file saved as: {output_file}")
    except Exception as e:
        raise RuntimeError(f"Failed to save Excel file: {e}")

# ----------------------
# COMPLETE DATA CLEANING
# ----------------------
def main():
    """Main function to run the Zoho CRM data cleaning process"""
    
    statuses = [
        "Lead status : N/A", "Sub. - Not Retained", "Sub. - Signed Retainer", "F/U Quest. Out",
        "F/U Quest. Submitted", "F/U Quest. 2 Submitted", "Ready to Vet - Evidence Reviewed",
        "Backup Plaintiff", "Plaintiff", "Do Not Contact", "Does Not Qualify", "Unresponsive",
        "Junk/Troll", "Qualify for settlement", "Agrees to settlement", "Claim Settled", "Arbitration Required"
    ]
    
    print("📥 Zoho CRM Data Downloader")
    print("=" * 50)
    
    # Get campaign name from user
    campaign_name = input("\nEnter the campaign name (e.g., 'eBay'): ").strip()
    if not campaign_name:
        print("⚠️ Campaign name cannot be empty")
        return
    
    print("\nAvailable Lead Status values:")
    for i, status in enumerate(statuses, 1):
        print(f"{i:2d}. {status}")
    
    print("\nSelect statuses by entering numbers separated by commas (e.g., 1,3,5)")
    print("Or enter 'all' to select all statuses")
    
    # Get user selection
    while True:
        user_input = input("\nYour selection: ").strip()
        
        if user_input.lower() == 'all':
            selected_statuses = statuses
            break
        
        try:
            indices = [int(x.strip()) for x in user_input.split(',')]
            selected_statuses = []
            
            for index in indices:
                if 1 <= index <= len(statuses):
                    selected_statuses.append(statuses[index - 1])
                else:
                    print(f"⚠️  Invalid number: {index}. Please use numbers 1-{len(statuses)}")
                    break
            else:
                if selected_statuses:
                    break
                else:
                    print("⚠️  No valid selections made.")
        except ValueError:
            print("⚠️  Invalid input. Please enter numbers separated by commas.")
    
    if not selected_statuses:
        print("⚠️ Please select at least one Lead Status.")
        return
    
    print(f"\n📋 Selected statuses: {len(selected_statuses)} items")
    for status in selected_statuses:
        print(f"   • {status}")
    
    # Confirm before proceeding
    confirm = input("\nProceed with data fetch? (y/n): ").strip().lower()
    if confirm != 'y':
        print("❌ Operation cancelled.")
        return

    try:
        print("\n🔄 Running...")

        # Fetch from Zoho
        print("🔑 Getting access token...")
        access_token = get_access_token()
        print(access_token)
        leads_criteria = " or ".join(f"(Lead_Status = '{escape_coql_string(s)}')" for s in selected_statuses)

        query = """
        select
            First_Name,
            Last_Name,
            Email,
            Phone,
            Lead_Status,
            Unique_Data,
            Street,
            City,
            State,
            State_Data,
            Zip_Code
        from Leads
        where
            (
                (
                    (
                        (Campaign = 'Activision')
                        and (Tag != 'Duplicate Record')
                    )
                    and (Lead_Status in ("F/U Quest. Submitted", "F/U Quest. 2 Submitted", "Ready to Vet - Evidence Reviewed"))
                )
                and (Notice_Sent = 'false')
            )
        """

        print(query)
        "SELECT First_Name, Last_Name, Email, Lead_Status FROM Leads WHERE (Lead_Status = 'Do Not Contact' OR Lead_Status = 'Does Not Qualify') AND Campaign = 'eBay' AND Notice_Sent = false"

        query = "SELECT First_Name, Last_Name, Email FROM Leads WHERE (Lead_Status = 'Do Not Contact' OR Lead_Status = 'Does Not Qualify') AND Campaign = 'eBay'"
        
        data = run_coql_query(access_token, query)
        
        
        # Create temp file names
        temp_dir = tempfile.mkdtemp()
        raw_path = os.path.join(temp_dir, "raw_data.xlsx")
        clean_path = os.path.join(temp_dir, "clean_data.xlsx")
        zip_name = f"zoho_{campaign_name.lower()}_cleaned.zip"
        zip_path = os.path.join(OUTPUT_DIR, zip_name)
        
        try:
            # Save raw data
            pd.DataFrame(data).to_excel(raw_path, index=False)
            
            # Process data
            df_raw = pd.read_excel(raw_path, dtype=str)
            df_raw = auto_rename_columns(df_raw)
            df_raw = df_raw.fillna("").astype(str)
            df_raw = df_raw.applymap(lambda x: x.strip() if isinstance(x, str) else x)
            
            # Load reference data
            ref_df = pd.read_excel(REFERENCE_FILE, dtype=str)
            ref_df = ref_df.rename(columns={
                'City': 'City', 'State ID': 'State Data',
                'State Name': 'State', 'Zip Code': 'Zip Code'
            })
            ref_df['Zip Code'] = ref_df['Zip Code'].str.zfill(5)
            ref_df['City'] = ref_df['City'].str.title().str.strip()
            ref_df['State Data'] = ref_df['State Data'].str.upper().str.strip()
            ref_df['State'] = ref_df['State'].str.upper().str.strip()
            
            # Process and save cleaned data
            clean_df, flagged_df = process_rows(df_raw, ref_df)
            save_to_excel(clean_df, flagged_df, clean_path)
            
            # Create ZIP archive
            with zipfile.ZipFile(zip_path, 'w') as zipf:
                zipf.write(raw_path, arcname=f"raw_{campaign_name.lower()}.xlsx")
                zipf.write(clean_path, arcname=f"cleaned_{campaign_name.lower()}.xlsx")
            
            print(f"✅ Process completed. Output ZIP: {zip_path}")
            
        finally:
            # Clean up temp files
            try:
                if os.path.exists(raw_path):
                    os.unlink(raw_path)
                if os.path.exists(clean_path):
                    os.unlink(clean_path)
                if os.path.exists(temp_dir):
                    os.rmdir(temp_dir)
            except Exception as e:
                print(f"⚠️ Warning: Could not clean up temp files: {e}")
        
    except Exception as e:
        print(f"❌ Error: {e}")

if __name__ == "__main__":
    main()
        

# ---------------------
# STREAMLIT APPLICATION
# ---------------------
# st.set_page_config(page_title="Zoho CRM Data Cleaner", layout="wide")
# st.title("📥 Zoho CRM Data Downloader")

# statuses = [
#     "Lead status : N/A", "Sub. - Not Retained", "Sub. - Signed Retainer", "F/U Quest. Out",
#     "F/U Quest. Submitted", "F/U Quest. 2 Submitted", "Ready to Vet - Evidence Reviewed",
#     "Backup Plaintiff", "Plaintiff", "Do Not Contact", "Does Not Qualify", "Unresponsive",
#     "Junk/Troll", "Qualify for settlement", "Agrees to settlement", "Claim Settled", "Arbitration Required"
# ]

# selected_statuses = st.multiselect("Select Lead Status values", statuses)


# if st.button("Fetch Data"):
#     if not selected_statuses:
#         st.warning("⚠️ Please select at least one Lead Status.")
#     else:
#         with st.spinner("Running..."):
#             try:
#                 # Fetch from Zoho
#                 access_token = get_access_token()
#                 conditions = " or ".join(f"(Lead_Status = '{escape_coql_string(s)}')" for s in selected_statuses)
#                 query = (
#                     "select First_Name, Last_Name, Email, Phone, Lead_Status, Unique_Data, Street, City, State, State_Data, Zip_Code, "
#                     "Question_5, FQuestion_5, FAnswer_5, Question_21, Question_2 "
#                     "from Leads "
#                     "where ((((Campaign = 'eBay') and (Tag != 'Duplicate Record')) and "
#                     f"({conditions})) and "
#                     "(Notice_Sent = false))"
#                 )
#                 data = run_coql_query(access_token, query)
#                 raw_path = os.path.join(INPUT_DIR, RAW_FILE_NAME)
#                 pd.DataFrame(data).to_excel(raw_path, index=False)

#                 # Reload the Excel to apply normalization
#                 df_raw = pd.read_excel(raw_path, dtype=str)
#                 df_raw = auto_rename_columns(df_raw)
#                 df_raw = df_raw.fillna("").astype(str)
#                 df_raw = df_raw.applymap(lambda x: x.strip() if isinstance(x, str) else x)

#                 # Load reference data
#                 ref_df = pd.read_excel(REFERENCE_FILE, dtype=str)
#                 ref_df = ref_df.rename(columns={
#                     'City': 'City', 'State ID': 'State Data',
#                     'State Name': 'State', 'Zip Code': 'Zip Code'
#                 })
#                 ref_df['Zip Code'] = ref_df['Zip Code'].str.zfill(5)
#                 ref_df['City'] = ref_df['City'].str.title().str.strip()
#                 ref_df['State Data'] = ref_df['State Data'].str.upper().str.strip()
#                 ref_df['State'] = ref_df['State'].str.upper().str.strip()

#                 # ✅ Use df_raw directly here
#                 clean_df, flagged_df = process_rows(df_raw, ref_df)
#                 cleaned_path = os.path.join(OUTPUT_DIR, CLEANED_FILE_NAME)
#                 save_to_excel(clean_df, flagged_df, cleaned_path)

#                 # Zip files
#                 zip_buffer = BytesIO()
#                 with zipfile.ZipFile(zip_buffer, "w") as zipf:
#                     zipf.write(raw_path, arcname=RAW_FILE_NAME)
#                     zipf.write(cleaned_path, arcname=CLEANED_FILE_NAME)
#                 zip_buffer.seek(0)

#                 st.success("✅ Process completed.")
#                 st.download_button("⬇️ Download ZIP (raw + cleaned)", data=zip_buffer, file_name="zoho_cleaned.zip")

#             except Exception as e:
#                 st.error(f"❌ Error: {e}")