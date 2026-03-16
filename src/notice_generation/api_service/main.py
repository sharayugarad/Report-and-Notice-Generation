from fastapi import FastAPI, UploadFile, Form, File, HTTPException
from fastapi.responses import StreamingResponse
from typing import List
from pydantic import BaseModel
import pandas as pd

from io import BytesIO

import os
import sys
import requests
from pathlib import Path
from datetime import datetime, timedelta

# ---------------------------------------------------------------------------
# Path setup — allows running from the project root:
#   uvicorn src.notice_generation.api_service.main:app --reload
# OR from inside the api_service directory:
#   uvicorn main:app --reload
# ---------------------------------------------------------------------------
_this_dir = Path(__file__).resolve().parent          # .../api_service/
_src_dir = str(_this_dir.parents[1])                 # .../src/

# Add src/ so "notice_generation.*" imports work
if _src_dir not in sys.path:
    sys.path.insert(0, _src_dir)

# Add api_service/ so sibling imports (helper, cleaner_logic, …) work
# regardless of the current working directory
_api_dir = str(_this_dir)
if _api_dir not in sys.path:
    sys.path.insert(0, _api_dir)

# Load secrets from centralized config (replaces load_dotenv)
from notice_generation.config import load_secrets


# ------------------------
# IMPORTS FROM `helper.py`
# ------------------------
from helper import (
    get_access_token,
    zoho_headers,
    escape_coql_string,
    IMAGE_CTYPES,
    DEFAULT_FIELDS,
    _normalize_statuses,
    extract_lead_id_from_row,
    fetch_zoho_data,
    fetch_zoho_signatures
)

# -------------------------------
# IMPORTS FROM `cleaner_logic.py`
# -------------------------------
from cleaner_logic import (
    auto_rename_columns,
    process_data,
    create_zip_bytes
)

# -------------------------------
# IMPORTS FROM `notice_logic.py`
# -------------------------------
from notice_logic import generate_notices_zip


# -----------------------------
# LOAD CONFIG AND STARTUP DATA
# -----------------------------
app = FastAPI()


# -----------------------
# LOAD REFERENCE ZIP DATA
# -----------------------
# Resolve uszips.xlsx relative to this file so it works from any working dir
_uszips_path = _this_dir.parent / "core" / "uszips.xlsx"
if not _uszips_path.exists():
    # Fallback: check project-level data/ folder
    _uszips_path = _this_dir.parents[2] / "data" / "uszips.xlsx"
REFERENCE_DF = pd.read_excel(str(_uszips_path))


# --------------------------
# ENDPOINT: GENERATE REPORTS
# --------------------------
@app.post("/generate-reports/")
async def generate_reports(
    campaign_name: str = Form(...),
    tag_exclude: str = Form("Duplicate Record"),
    notice_sent: str = Form("false"),
    selected_statuses: List[str] = Form(...)
):
    try:
        import time
        import datetime

        # Record start time
        start_time = time.time()
        start_datetime = datetime.datetime.now()
        print(f"Start time: {start_datetime.strftime('%Y-%m-%d %H:%M:%S')}")

        # STEP 1: FETCH DATA
        print("Fetching the data from Zoho CRM")
        raw_df = fetch_zoho_data(selected_statuses, campaign_name, tag_exclude, notice_sent)

        # STEP 2: RENAME COLUMNS
        print("Auto renaming the columns")
        raw_df = auto_rename_columns(raw_df)

        # STEP 3: PROCESS AND CLEAN THE EXCEL DATA
        print("Cleaning the RAW Excel data")
        cleaned_df, flagged_df = process_data(raw_df, REFERENCE_DF)

        # STEP 4: CREATE ZIP
        print("Making the ZIP file")
        zip_buffer = create_zip_bytes(raw_df, cleaned_df, flagged_df, campaign_name)

        # Record end time and calculate duration
        end_time = time.time()
        duration = end_time - start_time
        print(f"Total time: {duration}")
        
        # STEP 5: RETURN DOWNLOAD
        return StreamingResponse(
            zip_buffer,
            media_type="application/zip",
            headers={
                "Content-Disposition": f"attachment; filename=raw_cleaned_{campaign_name.lower()}.zip"
            }
        )

    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


# --------------------------
# ENDPOINT: GENERATE NOTICES
# --------------------------
@app.post("/generate-notices/")
async def generate_notices(
    campaign_name: str = Form(...),
    selected_statuses: List[str] = Form(...),
    tag_exclude: str = Form("Duplicate Record"),
    notice_sent: str = Form("false"),       # keep for backward compatibility
    template_path: str = Form(...),         # NEW: actual upload
    template_file: UploadFile = File(None)
):
    try:
        template_bytes = await template_file.read() if template_file else None
        zip_buf = generate_notices_zip(
            reference_df=REFERENCE_DF,
            template_path=template_path,            # may be None
            template_bytes=template_bytes,          # NEW
            campaign_name=campaign_name,
            selected_statuses=selected_statuses,
            tag_exclude=tag_exclude,
            notice_sent=notice_sent,
        )
        return StreamingResponse(
            zip_buf,
            media_type="application/zip",
            headers={"Content-Disposition": f"attachment; filename=notices_{campaign_name.lower()}.zip"}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


# -------------------------------------
# LEAD STATUS OPTIONS (FOR FRONTEND UI)
# -------------------------------------

@app.get("/lead-status-options")
def lead_status_options():
    return {
        "status_options": [
            "N/A", "Sub. - Not Retained", "Sub. - Signed Retainer", "F/U Quest. Out",
            "F/U Quest. Submitted", "F/U Quest. 2 Submitted", "Ready to Vet - Evidence Reviewed",
            "Backup Plaintiff", "Plaintiff", "Do Not Contact", "Does Not Qualify", "Unresponsive",
            "Junk/Troll", "Qualify for settlement", "Agrees to settlement", "Claim Settled", "Arbitration Required", "Class Member",
            "Retention Terminated", "Leads with Invalid data", "Duplicate", "Vetted – Evidence Required"
        ]
    }

# ---------
# ROOT TEST
# ---------
@app.get("/")
def root():
    return {"message": "Zoho CRM Cleaner API is running"}



