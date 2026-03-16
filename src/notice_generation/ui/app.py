# ---------
# BOOTSTRAP
# ---------
import os, sys
from pathlib import Path
from io import BytesIO
from datetime import datetime, timedelta
import streamlit as st
import hashlib
import re
import uuid

# -----------------------
# RESOLVE IMPORTANT PATHS
# -----------------------
APP_FILE = Path(__file__).resolve()
PKG_DIR  = APP_FILE.parents[1]
SRC_DIR  = APP_FILE.parents[2]
ROOT_DIR = APP_FILE.parents[3]
CORE_DIR = PKG_DIR / "core"
UI_DIR   = PKG_DIR / "ui"
API_DIR  = PKG_DIR / "api_service"
DATA_DIR = ROOT_DIR / "data"

# ENSURE 'SRC' IS ON SYS.PATH SO WE CAN IMPORT 'NOTICE_GENERATION.*'
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

# -----------------------------------------
# LOAD SECRETS FROM secrets.local.env FILE
# -----------------------------------------
from notice_generation.config import load_secrets, credentials as LOADED_CREDENTIALS

# --------------------
# AUTHENTICATION SETUP
# --------------------
st.set_page_config(page_title="Reports & Notices", page_icon="📄", layout="centered")

# Initialize session state for authentication
if 'authenticated' not in st.session_state:
    st.session_state.authenticated = False

# Define credentials from config loader (falls back to hardcoded defaults)
CREDENTIALS = LOADED_CREDENTIALS if LOADED_CREDENTIALS else {
    "admin": hashlib.sha256("reports$notices@2026".encode()).hexdigest(),
    "lakshmi": hashlib.sha256("deepak$zlk@2026".encode()).hexdigest(),
}

def check_password(username, password):
    """Verify username and password"""
    hashed_password = hashlib.sha256(password.encode()).hexdigest()
    return username in CREDENTIALS and CREDENTIALS[username] == hashed_password

def login_page():
    """Display login form"""
    st.title("🔐 Login - Reports & Notices")
    st.write("Please enter your credentials to access the application.")
    
    with st.form("login_form"):
        username = st.text_input("Username")
        password = st.text_input("Password", type="password")
        submit = st.form_submit_button("Login", use_container_width=True)
        
        if submit:
            if check_password(username, password):
                st.session_state.authenticated = True
                st.session_state.username = username
                st.rerun()
            else:
                st.error("❌ Invalid username or password")

def logout():
    """Logout function"""
    st.session_state.authenticated = False
    st.session_state.username = None
    st.rerun()

# Check authentication first
if not st.session_state.authenticated:
    login_page()
    st.stop()  # Stop execution here if not authenticated

# -----------------------
# MAIN APPLICATION (ONLY RUNS AFTER LOGIN)
# -----------------------

# Sidebar: user info + navigation
with st.sidebar:
    st.write(f"👤 **{st.session_state.username}**")
    if st.button("Logout", use_container_width=True):
        logout()

    st.write("---")

    page = st.radio(
        "Navigation",
        ["📊 Reports & Notices", "🧹 Deduplication", "📤 Upload & Clean"],
        label_visibility="collapsed",
    )

# -----------------------
# INTERNAL IMPORTS
# -----------------------
import notice_generation.api_service.notice_logic as nl
from notice_generation.api_service.helper import fetch_campaign_names

# HELPER TO LOCATE USZIPS.XLSX
def find_uszips_xlsx() -> Path:
    candidates = [
        DATA_DIR / "uszips.xlsx",
    ]
    for p in candidates:
        if p.exists():
            return p
    cwd_candidate = Path.cwd() / "uszips.xlsx"
    if cwd_candidate.exists():
        return cwd_candidate
    raise FileNotFoundError(f"Could not find uszips.xlsx. Tried: {', '.join(map(str, candidates+[cwd_candidate]))}")

# INTERNAL IMPORTS
from notice_generation.api_service.helper import fetch_zoho_data, get_access_token
from notice_generation.api_service.cleaner_logic import auto_rename_columns, process_data, create_zip_bytes
from notice_generation.api_service.notice_logic import generate_notices_zip

# --------------------
# STREAMLIT PAGE SETUP
# --------------------

import pandas as pd

try:
    REFERENCE_DF = pd.read_excel(find_uszips_xlsx())
except Exception as e:
    st.error(f"Could not load 'uszips.xlsx': {e}")
    st.stop()

# -------------------------------------------------
# LEAD STATUS OPTIONS
# -------------------------------------------------
STATUS_OPTIONS = [
    "Plaintiff",
    "Backup Plaintiff",
    "Ready to Vet - Evidence Reviewed",
    "F/U Quest. Submitted",
    "F/U Quest. Out",
    "Sub. - Signed Retainer",
    "Sub. - Not Retained",
    "Unresponsive",
    "Junk/Troll",
    "Does Not Qualify",
    "Do Not Contact",
    "Arbitration Required",
    "Claim Settled",
    "Agrees to settlement",
    "Qualify for settlement",
    "N/A",
    "F/U Quest. 2 Submitted",
    "Class Member",
    "Ready to Vet – Evidence Reviewed",
    "Retention Terminated",
    "Leads with Invalid data",
    "Duplicate",
    "Vetted – Evidence Required"
]

# ---------------------------
# MINIMAL WRAPPER FOR REPORTS
# ---------------------------
def generate_reports(
    campaign_name: str,
    selected_statuses: list[str],
    tag_exclude: str = "Duplicate Record",
    notice_sent: str = "false",
) -> BytesIO:
    """
    End-to-end (no HTTP): fetch Zoho -> auto-rename -> clean -> zip (raw + cleaned).
    """
    import time, datetime as _dt

    start_time = time.time()
    st.write(f"▶️ Start: {_dt.datetime.now():%Y-%m-%d %H:%M:%S}")

    # STEP 1: FETCH DATA
    st.write("Fetching the data from Zoho CRM …")
    raw_df = fetch_zoho_data(
        selected_statuses=selected_statuses,
        campaign_name=campaign_name,
        tag_exclude=tag_exclude,
        notice_sent=notice_sent,
    )

    # STEP 2: RENAME COLUMNS
    st.write("Auto renaming the columns…")
    raw_df = auto_rename_columns(raw_df)

    # STEP 3: PROCESS AND CLEAN
    st.write("Cleaning the RAW Excel data…")
    cleaned_df, flagged_df = process_data(raw_df, REFERENCE_DF)

    # STEP 4: CREATE ZIP (RAW + CLEANED)
    st.write("Making the ZIP file…")
    zip_buffer = create_zip_bytes(raw_df, cleaned_df, flagged_df, campaign_name)

    # STEP 5: PRINT PROCESSING TIME AND RETURN ZIP FILE
    st.write(f"✅ Done in {time.time() - start_time:.2f}s")
    return zip_buffer

# ============================================================
# LEAD DEDUPLICATION — CONFIG
# ============================================================
COL_FIRST     = "First Name"
COL_LAST      = "Last Name"
COL_EMAIL     = "Email"
COL_PHONE     = "Phone"
COL_STREET    = "Street"
COL_FULL_ADDR = "Full Address"
OUT_REASON    = "Duplicate Reason"
OUT_ACTION    = "Action Needs To be Perform"
OUT_PRIORITY  = "Duplicate Priority"

# ============================================================
# LEAD DEDUPLICATION — NORMALIZATION HELPERS
# ============================================================
def norm_str(x):
    if x is None:
        return ""
    s = str(x).strip()
    return "" if s.lower() in {"nan", "none", "<na>"} else s.lower()

def norm_email(x):
    s = norm_str(x)
    s = re.sub(r"\s+", "", s)
    return s

def norm_phone(x):
    s = norm_str(x)
    s = s.replace(".0", "") if s.endswith(".0") else s
    return re.sub(r"\D+", "", s)

def norm_zip(x):
    s = norm_str(x)
    s = s.replace(".0", "") if s.endswith(".0") else s
    return re.sub(r"\D+", "", s)

def norm_name(first, last):
    f = re.sub(r"[^\w\s]", "", norm_str(first))
    l = re.sub(r"[^\w\s]", "", norm_str(last))
    return (f + " " + l).strip()

def norm_full_address(addr):
    """Normalize Full Address string for matching (P2, P5)."""
    s = norm_str(addr)
    return re.sub(r"[\s,]+", " ", s).strip()

def norm_partial_address(full_addr, street):
    """Derive partial address (city, state, zip) by stripping the street
    portion from Full Address — used for looser P3 matching."""
    fa = norm_str(full_addr)
    st = norm_str(street)
    # Try to strip leading street from the full address
    if st and fa.startswith(st):
        partial = fa[len(st):]
    else:
        # Fallback: remove everything before the first comma
        parts = fa.split(",", 1)
        partial = parts[1] if len(parts) > 1 else fa
    return re.sub(r"[\s,]+", " ", partial).strip()

def gen_group_id():
    return str(uuid.uuid4())

# ============================================================
# LEAD DEDUPLICATION — MAIN ENGINE
# ============================================================
def dedupe_leads(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()

    # Ensure required columns exist
    for col in [COL_FIRST, COL_LAST, COL_EMAIL, COL_PHONE, COL_STREET]:
        if col not in out.columns:
            out[col] = ""

    # Build Full Address if it's missing or empty (backward-compat with old schema)
    if COL_FULL_ADDR not in out.columns or out[COL_FULL_ADDR].astype(str).str.strip().eq("").all():
        # Try to build from ZIP-lookup columns (with "Code")
        _city_col  = "City (from ZIP Code)"  if "City (from ZIP Code)"  in out.columns else None
        _state_col = "State-ID (from ZIP Code)" if "State-ID (from ZIP Code)" in out.columns else None
        _zip_col   = "ZIP Code" if "ZIP Code" in out.columns else "Zip Code"

        _city  = out[_city_col].fillna("").astype(str).str.strip()  if _city_col  in out.columns else pd.Series("", index=out.index)
        _state = out[_state_col].fillna("").astype(str).str.strip() if _state_col in out.columns else pd.Series("", index=out.index)
        _zip   = out[_zip_col].fillna("").astype(str).str.strip()   if _zip_col   in out.columns else pd.Series("", index=out.index)
        _street = out[COL_STREET].fillna("").astype(str).str.strip()

        out[COL_FULL_ADDR] = _street.str.cat(
            [_city, _state.str.cat(_zip, sep=" ")],
            sep=", "
        ).str.replace(r"^,\s*", "", regex=True).str.strip(" ,")

    # Normalized fields
    out["_name"]  = [norm_name(a, b) for a, b in zip(out[COL_FIRST], out[COL_LAST])]
    out["_email"] = out[COL_EMAIL].map(norm_email)
    out["_phone"] = out[COL_PHONE].map(norm_phone)
    out["_addr"]  = out[COL_FULL_ADDR].map(norm_full_address)
    out["_addr_partial"] = [
        norm_partial_address(fa, st)
        for fa, st in zip(out[COL_FULL_ADDR], out[COL_STREET])
    ]

    # Output columns
    out[OUT_REASON]   = ""
    out[OUT_PRIORITY] = ""
    out[OUT_ACTION]   = ""

    def tag(idxs, priority, reason, action):
        if len(idxs) < 2:
            return
        out.loc[idxs, OUT_PRIORITY] = priority
        out.loc[idxs, OUT_REASON]   = reason
        out.loc[idxs, OUT_ACTION]   = action

    # ========================================================
    # P0 — Same Email
    # Lead came from 2 different sources (Zoho & Wordpress).
    # Email is the strongest single identifier.
    # ========================================================
    email_counts = out["_email"].value_counts(dropna=False)
    for em in email_counts[email_counts > 1].index:
        if em == "":
            continue
        idxs = out.index[out["_email"] == em].tolist()
        tag(idxs, "P0", "Same Email (duplicate from multiple sources)", "Keep one, merge rest")

    # ========================================================
    # P1 — Same Phone
    # Same person / family members / siblings / husband-wife.
    # Phone is a strong personal identifier.
    # ========================================================
    base = out[out[OUT_PRIORITY] == ""].copy()
    for phone, sub in base.groupby("_phone"):
        if phone == "" or len(sub) <= 1:
            continue
        tag(
            sub.index.tolist(),
            "P1",
            "Same Phone Number (same person, family member, or shared phone)",
            "Review — likely same person or family"
        )

    # ========================================================
    # P2 — Same Name + Same Full Address (Street, City, State, ZIP)
    # Different email and/or phone.
    # Same person at the same address with different contact info.
    # ========================================================
    base = out[out[OUT_PRIORITY] == ""].copy()
    base["_k"] = base["_name"] + "|" + base["_addr"]
    for key, sub in base.groupby("_k"):
        parts = key.split("|")
        # _name is the first part, _addr is street|city|state|zip (4 parts)
        # so key = name|street|city|state|zip — skip if name or any addr part is blank
        if any(part == "" for part in parts):
            continue
        if len(sub) > 1:
            tag(
                sub.index.tolist(),
                "P2",
                "Same Name and Same Full Address (Street, City, State, ZIP) with different email and/or phone",
                "Same person at same address — merge contact info"
            )

    # ========================================================
    # P3 — Same Name + Same Partial Address (City, State, ZIP)
    # Street may differ. Different email and/or phone.
    # Same person at same area or slightly varying address.
    # Manual review needed.
    # ========================================================
    base = out[out[OUT_PRIORITY] == ""].copy()
    base["_k"] = base["_name"] + "|" + base["_addr_partial"]
    for key, sub in base.groupby("_k"):
        parts = key.split("|")
        # key = name|city|state|zip — skip if any part is blank
        if any(part == "" for part in parts):
            continue
        if len(sub) > 1:
            tag(
                sub.index.tolist(),
                "P3",
                "Same Name and Same Area (City, State, ZIP) with different street, email, and/or phone",
                "Same person or nearby address — manual review needed"
            )

    # ========================================================
    # P4 — Same Name only
    # Different email, phone, and address.
    # Weakest name-based match. Manual review needed.
    # ========================================================
    base = out[out[OUT_PRIORITY] == ""].copy()
    for name, sub in base.groupby("_name"):
        if name == "" or len(sub) <= 1:
            continue
        tag(
            sub.index.tolist(),
            "P4",
            "Same Name only (different email, phone, and address)",
            "Weak match — manual review needed"
        )

    # ========================================================
    # P5 — Same Full Address (Street, City, State, ZIP) only
    # Different name, email, and phone.
    # Different people at the same location. Manual review needed.
    # ========================================================
    base = out[out[OUT_PRIORITY] == ""].copy()
    for addr, sub in base.groupby("_addr"):
        if addr == "" or len(sub) <= 1:
            continue
        # Ensure name, phone, email all differ (truly address-only match)
        if (
            sub["_name"].nunique(dropna=False) > 1
            and sub["_phone"].nunique(dropna=False) > 1
            and sub["_email"].nunique(dropna=False) > 1
        ):
            tag(
                sub.index.tolist(),
                "P5",
                "Same Full Address only (different name, email, and phone)",
                "Household match — manual review needed"
            )

    # Cleanup helper cols
    out.drop(columns=[c for c in out.columns if c.startswith("_")], inplace=True, errors="ignore")

    # ========================================================
    # REORDER COLUMNS
    # ========================================================
    column_order = [
        "First Name",
        "Last Name",
        "Email",
        "Phone",
        "Lead_Status",
        "Unique_Data",
        "Street",
        "Full Address",
        OUT_PRIORITY,
        OUT_REASON,
        OUT_ACTION,
    ]

    # Get all other columns not in the specified order
    other_cols = [col for col in out.columns if col not in column_order]

    # Create final column order: specified columns (that exist) + other columns
    final_order = [col for col in column_order if col in out.columns] + other_cols

    out = out[final_order]

    # Drop columns that should not appear in the output
    cols_to_drop = [
        'State (from ZIP Code)',        # ZIP-lookup (redundant)
        'State Data_id',                # JSON flattening artifact
    ]
    out.drop(columns=[c for c in cols_to_drop if c in out.columns],
             inplace=True, errors='ignore')

    return out

# =============================================
# PAGE ROUTING — based on sidebar navigation
# =============================================

if page == "📊 Reports & Notices":
    # -----------
    # DATA INPUTS
    # -----------
    st.title("Generate Reports & Notices")
    st.write("### Inputs")

    # Fetch campaign names from Zoho API
    try:
        campaigns = fetch_campaign_names(case_approach="Mass Arbitration")
    except Exception as e:
        st.error(f"Could not fetch campaigns: {e}")
        campaigns = []

    campaign_name = st.selectbox(
        "Campaign Name",
        campaigns,
        index=0 if campaigns else None,
        placeholder="Choose a campaign"
    )

    lead_statuses = st.multiselect(
        "Lead Status (multi-select)",
        options=STATUS_OPTIONS,
    )

    notice_status_option = st.radio(
        "Notice Status",
        ["All Clients", "Notice Sent Clients", "Notice Not Sent Clients"],
        horizontal=True,
        help="Filter reports by whether notices have been sent.",
    )

    exclude_tag_option = st.selectbox(
        "Exclude Tag",
        options=["Duplicate Record", "None"],
        index=0,
        help="Filter out records with this tag. Select 'None' to include all records.",
    )
    tag_exclude = "" if exclude_tag_option == "None" else exclude_tag_option

    with st.expander("Advanced"):
        uploaded_template = st.file_uploader("Upload Notice Template (.docx)", type=["docx"])
        default_template_path = st.text_input("OR template path on this machine (optional)", value="")

    # Map radio selection to the value expected by fetch_zoho_data
    _NOTICE_STATUS_MAP = {
        "Notice Sent Clients": "true",
        "Notice Not Sent Clients": "false",
        "All Clients": "all",
    }
    notice_sent_value = _NOTICE_STATUS_MAP[notice_status_option]

    st.write("---")
    tab_reports, tab_notices = st.tabs([
        "📊 Reports", "📄 Notices"
    ])

    # ----------------
    # TAB 1: GENERATE REPORTS
    # ----------------
    with tab_reports:
        if st.button("Generate Reports", use_container_width=True):
            if not campaign_name or not lead_statuses:
                st.error("Please provide Campaign Name and choose at least one Lead Status.")
            else:
                with st.spinner("Generating cleaned reports…"):
                    try:
                        zip_buf = generate_reports(
                            campaign_name=campaign_name,
                            selected_statuses=lead_statuses,
                            tag_exclude=tag_exclude,
                            notice_sent=notice_sent_value,
                        )
                        fname = f"reports_{campaign_name}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"
                        st.success("Done.")
                        st.download_button(
                            "Download Reports ZIP",
                            data=zip_buf.getvalue(),
                            file_name=fname,
                            mime="application/zip",
                            use_container_width=True,
                        )
                    except Exception as e:
                        st.error(f"Error while generating reports: {e}")

    # ----------------
    # TAB 2: GENERATE NOTICES
    # ----------------
    with tab_notices:
        # --- Data source selection ---
        notice_source = st.radio(
            "Data source",
            ["Fetch from CRM", "Upload Excel/CSV"],
            horizontal=True,
            key="notice_data_source",
        )

        notice_upload_df = None
        if notice_source == "Upload Excel/CSV":
            notice_file = st.file_uploader(
                "Upload Excel/CSV for notices", type=["xlsx", "csv"], key="notice_upload_file"
            )
            if notice_file:
                if notice_file.name.lower().endswith(".csv"):
                    notice_upload_df = pd.read_csv(notice_file)
                else:
                    notice_upload_df = pd.read_excel(notice_file)
                st.write("### Preview (first 5 rows):")
                st.dataframe(notice_upload_df.head())
                st.info(f"Total rows: {len(notice_upload_df)}")

        # --- Generate button ---
        if st.button("Generate Notices", type="primary", use_container_width=True):

            # Validation: CRM mode needs campaign + statuses; Upload mode needs a file
            if notice_source == "Fetch from CRM" and (not campaign_name or not lead_statuses):
                st.error("Please provide Campaign Name and choose at least one Lead Status.")
            elif notice_source == "Upload Excel/CSV" and notice_upload_df is None:
                st.error("Please upload an Excel or CSV file first.")
            else:
                # CHOOSE TEMPLATE SOURCE: UPLOADED FILE BYTES TAKE PRECEDENCE
                template_path = None
                template_bytes = None

                if uploaded_template is not None:
                    uploaded_template.seek(0)
                    template_bytes = uploaded_template.read()
                    template_path = None
                elif default_template_path.strip():
                    template_path = default_template_path.strip()
                    template_bytes = None
                else:
                    st.error("Please upload a DOCX template or provide a valid template path.")
                    st.stop()

                with st.spinner("Generating notices…"):
                    try:
                        zip_buf = generate_notices_zip(
                            reference_df=REFERENCE_DF,
                            campaign_name=campaign_name or "uploaded",
                            selected_statuses=lead_statuses if notice_source == "Fetch from CRM" else None,
                            tag_exclude=tag_exclude,
                            notice_sent=notice_sent_value,
                            template_path=template_path,
                            template_bytes=template_bytes,
                            input_df=notice_upload_df,
                        )

                        label = campaign_name or "uploaded"
                        fname = f"notices_{label}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"
                        st.success("Done.")
                        st.download_button(
                            "Download Notices ZIP",
                            data=zip_buf.getvalue(),
                            file_name=fname,
                            mime="application/zip",
                            use_container_width=True,
                        )
                    except Exception as e:
                        st.error(f"Error while generating notices: {e}")

# =============================================
# PAGE: DEDUPLICATION
# =============================================
elif page == "🧹 Deduplication":
    st.title("Lead Deduplication Platform")
    st.write("Upload a CSV or Excel file to find and flag duplicate leads.")

    dedup_file = st.file_uploader("Upload CSV/Excel", type=["csv", "xlsx"], key="dedup_file")

    if dedup_file:
        # Read as strings to preserve formatting
        if dedup_file.name.lower().endswith(".csv"):
            dedup_df = pd.read_csv(
                dedup_file,
                dtype=str,
                keep_default_na=False,
                skip_blank_lines=False,
                engine="python",
            )
        else:
            dedup_df = pd.read_excel(
                dedup_file,
                dtype=str,
                na_filter=False,
            )

        st.write("### Preview:")
        st.dataframe(dedup_df.head())
        st.info(f"Rows read from file: {len(dedup_df)}")

        if st.button("Run Deduplication", use_container_width=True):
            result = dedupe_leads(dedup_df)
            st.success("Done!")
            st.info(f"Rows in output: {len(result)} (should match input)")

            st.write("### Full Result:")
            st.dataframe(result)

            # Generate output filename from original filename
            original_name = Path(dedup_file.name).stem
            output_filename = f"{original_name}_deduped.xlsx"

            buffer = BytesIO()
            with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
                result.to_excel(writer, index=False)
            buffer.seek(0)

            st.download_button(
                "Download Deduped Excel",
                buffer,
                file_name=output_filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

# =============================================
# PAGE: UPLOAD & CLEAN
# =============================================
elif page == "📤 Upload & Clean":
    st.title("Upload & Clean Local Data")
    st.write("Upload a local Excel or CSV file to run the same cleaning & validation pipeline used for CRM data.")

    upload_file = st.file_uploader(
        "Upload Excel/CSV", type=["xlsx", "csv"], key="upload_clean_file"
    )

    if upload_file:
        # Read the uploaded file into a DataFrame
        if upload_file.name.lower().endswith(".csv"):
            upload_df = pd.read_csv(upload_file)
        else:
            upload_df = pd.read_excel(upload_file)

        st.write("### Preview (first 5 rows):")
        st.dataframe(upload_df.head())
        st.info(f"Total rows: {len(upload_df)}  |  Columns: {len(upload_df.columns)}")

        if st.button("Clean & Process", use_container_width=True):
            with st.spinner("Cleaning & processing…"):
                try:
                    import time as _t

                    t0 = _t.time()

                    # Keep a copy of raw data before any transformations
                    raw_df = upload_df.copy()

                    # STEP 1: Auto-rename columns to match expected schema
                    st.write("Auto renaming columns…")
                    renamed_df = auto_rename_columns(upload_df)

                    # STEP 2: Clean & validate (same pipeline as Reports tab)
                    st.write("Cleaning & validating data…")
                    clean_df, flagged_df = process_data(renamed_df, REFERENCE_DF)

                    # STEP 3: Build ZIP (raw + cleaned/flagged)
                    file_stem = Path(upload_file.name).stem
                    st.write("Building ZIP…")
                    zip_buf = create_zip_bytes(raw_df, clean_df, flagged_df, file_stem)

                    elapsed = _t.time() - t0
                    st.success(
                        f"✅ Done in {elapsed:.2f}s  —  "
                        f"Clean: {len(clean_df)} rows  |  Flagged: {len(flagged_df)} rows"
                    )

                    fname = f"cleaned_{file_stem}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"
                    st.download_button(
                        "Download Cleaned ZIP",
                        data=zip_buf.getvalue(),
                        file_name=fname,
                        mime="application/zip",
                        use_container_width=True,
                    )
                except Exception as e:
                    st.error(f"Error while cleaning data: {e}")