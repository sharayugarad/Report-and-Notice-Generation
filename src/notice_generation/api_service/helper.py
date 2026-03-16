import os
import re
import requests
import numpy as np
import pandas as pd
from datetime import datetime, timedelta
from io import BytesIO
from typing import Optional, Union, Tuple, Dict, Any, List
from fastapi import FastAPI, UploadFile, Form, File, HTTPException
import threading
from PIL import Image, ImageOps, ImageFilter
import pytesseract
from docx.shared import Inches, Pt
import fitz
import time


# ---------------------------
# PDF RASTERIZATION (PYMUPDF)
# ---------------------------
try:
    import fitz
except Exception:
    fitz = None

# --------------
# THREADING LOCK
# --------------
_token_lock = threading.Lock()

# ---------------------
# MINI HELPER FUNCTIONS
# ---------------------
# def _zoho_get(url: str, *, stream: bool = False, timeout=60):
#     """Internal GET with Zoho headers."""
#     return requests.get(url, headers=zoho_headers(), stream=stream, timeout=timeout)

def _zoho_get(url: str, *, stream: bool = False, timeout=60, max_retries=3):
    """Internal GET with Zoho headers and retry logic."""
    import time
    
    for attempt in range(max_retries):
        try:
            return requests.get(url, headers=zoho_headers(), stream=stream, timeout=timeout)
        except requests.exceptions.ReadTimeout:
            if attempt < max_retries - 1:
                wait_time = 2 ** attempt  # 1s, 2s, 4s
                print(f"[retry] Zoho API timeout, waiting {wait_time}s before retry {attempt+1}/{max_retries}", flush=True)
                time.sleep(wait_time)
            else:
                print(f"[error] All {max_retries} retry attempts failed for: {url}", flush=True)
                raise
        except Exception as e:
            print(f"[error] Non-timeout error on attempt {attempt+1}: {e}", flush=True)
            raise

def _list_attachments_v7(lead_id: str):
    """Leads attachments (v7) with minimal fields."""
    url = f"https://www.zohoapis.com/crm/v7/Leads/{lead_id}/Attachments?fields=id,File_Name,Content_Type"
    r = _zoho_get(url, stream=False)
    if r.status_code != 200:
        return []
    return r.json().get("data", []) or []


def _download_attachment_v7(lead_id: str, att_id: str) -> BytesIO | None:
    """Download attachment bytes for a given attachment id."""
    url = f"https://www.zohoapis.com/crm/v7/Leads/{lead_id}/Attachments/{att_id}"
    r = _zoho_get(url, stream=True)
    if r.status_code != 200:
        return None
    bio = BytesIO(r.content)
    bio.seek(0)
    return bio


def _pdf_first_or_last_page_to_png(pdf_bytes: bytes, prefer_last: bool = True, dpi: int = 200) -> BytesIO | None:
    """
    Render first/last page of a PDF to PNG bytes (no alpha). Requires PyMuPDF.
    """
    if not fitz:
        return None
    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        page = doc[-1] if prefer_last else doc[0]
        zoom = dpi / 72.0
        mat = fitz.Matrix(zoom, zoom)
        pix = page.get_pixmap(matrix=mat, alpha=False)  # RGB
        png_bytes = pix.tobytes("png")
        out = BytesIO(png_bytes)
        out.seek(0)
        return out
    except Exception:
        return None


def _extract_signature_from_pdf(pdf_bytes: bytes) -> BytesIO | None:
    """
    Extract images from a PDF, looking for one that is a signature.
    Returns the first image found (as a BytesIO stream), or None if no images found.
    """
    if not fitz:
        return None
    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        
        for page in doc:
            # Extract all images on this page
            img_list = page.get_images(full=True)
            for img_index, img in enumerate(img_list):
                xref = img[0]
                base_image = doc.extract_image(xref)
                image_bytes = base_image["image"]  # Raw image data

                # If we found an image, return it
                img_stream = BytesIO(image_bytes)
                img_stream.seek(0)
                return img_stream
        return None  # Return None if no image found
    except Exception as e:
        print(f"[debug] Error extracting signature from PDF: {e}", flush=True)
        return None


# ---------------------
# GET ZOHO ACCESS TOKEN
# ---------------------
def get_access_token():
    """
    Refresh Zoho OAuth access token with caching + multi-DC fallback.
    Env:
      REFRESH_TOKEN, CLIENT_ID, CLIENT_SECRET
      Optional: ZOHO_ACCOUNTS_BASE (e.g., https://accounts.zoho.in)
    """
    # fast path (cached)
    if hasattr(get_access_token, "token") and hasattr(get_access_token, "expiry"):
        if datetime.now() < get_access_token.expiry:
            return get_access_token.token

    with _token_lock:
        # double-check cache
        if hasattr(get_access_token, "token") and hasattr(get_access_token, "expiry"):
            if datetime.now() < get_access_token.expiry:
                return get_access_token.token

        rt  = (os.getenv("REFRESH_TOKEN") or "").strip()
        cid = (os.getenv("CLIENT_ID") or "").strip()
        sec = (os.getenv("CLIENT_SECRET") or "").strip()
        missing = [k for k, v in {
            "REFRESH_TOKEN": rt, "CLIENT_ID": cid, "CLIENT_SECRET": sec
        }.items() if not v]
        if missing:
            raise RuntimeError(f"Missing env vars: {', '.join(missing)}")

        preferred = (os.getenv("ZOHO_ACCOUNTS_BASE") or "https://accounts.zoho.com").rstrip("/")
        candidates = [preferred]
        for base in ("https://accounts.zoho.com","https://accounts.zoho.in","https://accounts.zoho.eu",
                     "https://accounts.zoho.com.au","https://accounts.zoho.com.cn"):
            if base not in candidates:
                candidates.append(base)

        last_err = None
        print("[zoho] attempting token refresh…", flush=True)
        for base in candidates:
            try:
                url = f"{base}/oauth/v2/token"
                resp = requests.post(url, data={
                    "refresh_token": rt,
                    "client_id": cid,
                    "client_secret": sec,
                    "grant_type": "refresh_token",
                }, timeout=60)

                if resp.status_code != 200:
                    last_err = f"HTTP {resp.status_code} {base}: {resp.text[:500]}"
                    continue

                jd = resp.json()
            except Exception as e:
                last_err = f"{type(e).__name__} @ {base}: {e}"
                continue

            access = jd.get("access_token")
            if not access:
                last_err = f"No access_token from {base}: {str(jd)[:500]}"
                continue

            ttl = int(jd.get("expires_in", 3600))
            get_access_token.token  = access
            get_access_token.expiry = datetime.now() + timedelta(seconds=max(60, ttl - 60))
            print(f"[zoho] token OK via {base} (expires_in={ttl}s)", flush=True)
            return access

        raise RuntimeError(f"Zoho token refresh failed. Last error: {last_err}")

get_access_token()

# ---------------------------
# DEFINE ZOHO API URL HEADERS
# ---------------------------
def zoho_headers():
    token = get_access_token()
    # print(f"[zoho] headers built with token prefix: {str(token)[:12]}...", flush=True)
    return {"Authorization": f"Zoho-oauthtoken {token}"}


# ---------------------------------------
# FORMAT THE STRINGS FOR THE COQL QUERIES
# ---------------------------------------
def escape_coql_string(s: str) -> str:
    return s.replace("\\", "\\\\").replace("'", "\\'")


# ---------------------
# DIFFERENT IMAGE TYPES
# ---------------------
IMAGE_CTYPES = {"image/png", "image/jpeg", "image/jpg"}


# ----------------------------
# DEFAULT FIELDS IN THE REPORT
# ----------------------------
DEFAULT_FIELDS = [
    "id",
    "First_Name", "Last_Name", "Email", "Phone",
    "Lead_Status", "Unique_Data", "Street", "City", "State", "State_Data", "Zip_Code",
]


# ------------------------------------
# NORMALIZE THE SELECTED LEAD STATUSES
# ------------------------------------
def _normalize_statuses(selected_statuses: List[str]) -> List[str]:
    if selected_statuses and len(selected_statuses) == 1 and "," in selected_statuses[0]:
        return [s.strip() for s in selected_statuses[0].split(",")]
    return selected_statuses or []


# ---------------------------------------------------
# EXTRACT `RECORD ID` → `LEAD_ID` USED FOR SIGNATURES
# ---------------------------------------------------
def extract_lead_id_from_row(row) -> Optional[str]:
    """
    Uses your cleaned Excel's 'Record Id' (zcrm_...) as the only source of truth.
    Strips 'zcrm_' and returns the core id for Zoho API calls.
    """
    # rid = str(row.get("Record Id", "") or row.get("Record_Id", "")).strip()
    # if not rid:
    #     return None
    # return rid.replace("zcrm_", "")

    # 1) Try 'id' (may be float-looking like 4533...000.0 after Excel/CSV round-trip)
    raw = row.get("id") or row.get("Id") or row.get("ID")
    if raw is not None and str(raw).strip() not in ("", "nan"):
        s = str(raw).strip()
        s = s.replace("zcrm_", "")                 # in case it slips through
        # normalize numbers like "453322000012345678.0"
        if re.fullmatch(r"\d+(\.0)?", s):
            s = s.split(".")[0]
        # final guard: keep only digits (Zoho IDs are numeric)
        s = "".join(ch for ch in s if ch.isdigit())
        return s or None

    # 2) Fallback to 'Record Id' (zcrm_... style)
    rid = str(row.get("Record Id", row.get("Record_Id", ""))).strip()
    if rid:
        return rid.replace("zcrm_", "")

    return None


# ----------------------- 
# FETCH REPORTS FROM ZOHO
# -----------------------
def fetch_zoho_data(
        selected_statuses: List[str],
        campaign_name: str,
        tag_exclude: str,
        notice_sent: str,
        limit: int = 200,
        max_records: int = 100000
    ):
    
    access_token = get_access_token()

    # Normalize selected statuses
    if selected_statuses and isinstance(selected_statuses, list) and len(selected_statuses) == 1:
        if "," in selected_statuses[0]:
            selected_statuses = [s.strip() for s in selected_statuses[0].split(",")]

    # Build the IN clause with proper escaping
    escaped_statuses = [f"'{escape_coql_string(status)}'" for status in selected_statuses]
    status_criteria = f"Lead_Status in ({', '.join(escaped_statuses)})"

    # Build WHERE clause — omit Notice_Sent filter when notice_sent is "all"
    core_filter = f"""(
                    (
                        (Campaign = '{escape_coql_string(campaign_name)}')
                        AND (Tag != '{escape_coql_string(tag_exclude)}')
                    )
                    AND ({status_criteria})
                )"""

    if notice_sent.lower() == "all":
        where_clause = core_filter
    else:
        where_clause = f"""(
                {core_filter}
                AND (Notice_Sent = '{escape_coql_string(notice_sent)}')
            )"""

    base_query = f"""
        SELECT
            id,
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
            Zip_Code,
            Review_Status
        FROM Leads
        WHERE
            {where_clause}
    """.strip()

    # print("Base COQL Query:", base_query)
    
    url = "https://www.zohoapis.com/crm/v2/coql"
    headers = {
        "Authorization": f"Zoho-oauthtoken {access_token}",
        "Content-Type": "application/json"
    }

    all_data = []
    total_fetched = 0
    current_offset = 0

    while total_fetched < max_records:
        # Use proper COQL LIMIT syntax: LIMIT offset, limit
        paginated_query = f"{base_query} LIMIT {current_offset}, {limit}"
        
        # print(f"Actual COQL Query: {paginated_query}")

        # Make the API request
        # response = requests.post(url, headers=headers, json={"select_query": paginated_query})

        # Make the API request with retry logic
        for attempt in range(3):
            try:
                response = requests.post(url, headers=headers, json={"select_query": paginated_query}, timeout=60)
                break  # Success, exit retry loop
            except requests.exceptions.ReadTimeout:
                if attempt < 2:  # 0, 1 (so we retry twice)
                    wait_time = 2 ** attempt  # 1s, 2s
                    print(f"[retry] COQL query timeout, waiting {wait_time}s before retry {attempt+1}/3", flush=True)
                    time.sleep(wait_time)
                else:
                    print(f"[error] COQL query failed after 3 attempts for offset {current_offset}", flush=True)
                    raise HTTPException(status_code=408, detail="Zoho API timeout after retries")
            except Exception as e:
                print(f"[error] Non-timeout error in COQL query: {e}", flush=True)
                raise HTTPException(status_code=400, detail=f"COQL Error: {e}")

        # Check for response errors
        if response.status_code != 200:
            # print(f"API Error Response: {response.text}")
            raise HTTPException(status_code=400, detail=f"COQL Error: {response.text}")

        response_data = response.json()
        data = response_data.get("data", [])
        count = len(data)

        # print(f"Fetched {count} records at offset {current_offset}")

        if not data:
            # print("No more data found.")
            break

        # Append the data from the current page
        all_data.extend(data)
        total_fetched += count

        # Check if there are more records
        more_records = response_data.get("info", {}).get("more_records", False)
        if not more_records:
            # print("No more records available.")
            break

        # Move to next page
        current_offset += limit

        # If we've fetched all the records needed, break
        if total_fetched >= max_records:
            break

    print(f"Total records fetched: {total_fetched}")

    if not all_data:
        print("No data found.")
        return pd.DataFrame()

    return pd.DataFrame(all_data)

# --------------------------
# FETCH SIGNATURES FROM ZOHO
# --------------------------
# Aman Mishra is the Best person in the world not just world but whole universe not only universe buut in the multiverse of madness and he is greater than kang the boss and Galactus also
# def fetch_zoho_signatures(lead_id: str) -> Optional[Tuple[BytesIO, str]]:
#     """
#     Given a Zoho Lead record id (WITHOUT 'zcrm_' prefix),
#     fetch the signature image attachment as a BytesIO stream.
#     Strict rules:
#       - filename stem starts with <lead_id> (case-insensitive)
#       - AND ends with "_signature" OR "-signature" (case-insensitive)
#       - AND extension is one of .png, .jpg, .jpeg
#     Returns: (image_stream, file_extension) or None.
#     """
#     import os
#     from io import BytesIO
#     import requests

#     # LIST ATTACHMENTS
#     list_url = f"https://www.zohoapis.com/crm/v7/Leads/{lead_id}/Attachments?fields=id,File_Name,Content_Type,Created_Time"
#     lr = requests.get(list_url, headers=zoho_headers(), timeout=(5, 25))
#     if lr.status_code != 200:
#         print(f"[debug] attachments list failed for {lead_id}: {lr.status_code} {lr.text[:200]}", flush=True)
#         return None

#     data = lr.json().get("data", []) or []
#     lead = str(lead_id).strip().lower()

#     def is_image_by_ext(a):
#         ext = os.path.splitext((a.get("File_Name") or ""))[1].lower()
#         return ext in (".png", ".jpg", ".jpeg")

#     def stem_lower(a):
#         return os.path.splitext((a.get("File_Name") or ""))[0].strip().lower()

#     image_att = next(
#         (
#             a for a in data
#             if is_image_by_ext(a)
#             and stem_lower(a).startswith(lead)
#             and (stem_lower(a).endswith("_signature") or stem_lower(a).endswith("-signature"))
#         ),
#         None
#     )

#     if not image_att:
#         print(f"[debug] No strict signature match for lead_id={lead_id} "
#               f"(expect '<id>_signature.*' or '<id>-signature.*').", flush=True)
#         return None

#     att_id = image_att["id"]
#     fname = (image_att.get("File_Name") or "")
#     ext = os.path.splitext(fname)[1].lower() or ".png"  # use file extension (Content_Type often empty)

#     # DOWNLOAD BINARY
#     dl_url = f"https://www.zohoapis.com/crm/v7/Leads/{lead_id}/Attachments/{att_id}"
#     dr = requests.get(dl_url, headers=zoho_headers(), stream=True, timeout=(5, 25))
#     if dr.status_code != 200:
#         print(f"[debug] download failed for {lead_id} att_id={att_id}: {dr.status_code}", flush=True)
#         return None

#     bio = BytesIO(dr.content)
#     bio.seek(0)
#     return bio, ext

def fetch_zoho_signatures(lead_id: str, first_name: str = "", last_name: str = "") -> Optional[Tuple[BytesIO, str]]:
    """
    Given a Zoho Lead record id (WITHOUT 'zcrm_' prefix),
    fetch the signature image attachment as a BytesIO stream.
    Strict rules:
      - filename stem starts with <lead_id> (case-insensitive)
      - AND ends with "_signature" OR "-signature" (case-insensitive)
      - AND extension is one of .png, .jpg, .jpeg
    Fallback: If no standalone signature found, extract from PDF containing 'retainer_agreement', lead ID, or client names
    Returns: (image_stream, file_extension) or None.
    """
    import os
    from io import BytesIO
    import requests
    
    try:
        import fitz  # PyMuPDF for PDF processing
    except ImportError:
        print("[warning] PyMuPDF not installed. PDF signature extraction disabled.", flush=True)
        fitz = None

    # LIST ATTACHMENTS
    list_url = f"https://www.zohoapis.com/crm/v7/Leads/{lead_id}/Attachments?fields=id,File_Name,Content_Type,Created_Time"
    
    lr = requests.get(list_url, headers=zoho_headers(), timeout=60)
    if lr.status_code != 200:
        print(f"[debug] attachments list failed for {lead_id}: {lr.status_code} {lr.text[:200]}", flush=True)
        return None

    data = lr.json().get("data", []) or []
    lead = str(lead_id).strip().lower()

    # DEBUG: Print all attachments
    print(f"[debug] Attachments for lead_id={lead_id}:", flush=True)
    for i, att in enumerate(data):
        fname = att.get("File_Name", "")
        content_type = att.get("Content_Type", "")
        created = att.get("Created_Time", "")
        print(f"  [{i+1}] {fname} (type: {content_type}, created: {created})", flush=True)
    
    if not data:
        print(f"[debug] No attachments found for lead_id={lead_id}", flush=True)
        return None

    def is_image_by_ext(a):
        ext = os.path.splitext((a.get("File_Name") or ""))[1].lower()
        return ext in (".png", ".jpg", ".jpeg")

    def is_pdf_by_ext(a):
        ext = os.path.splitext((a.get("File_Name") or ""))[1].lower()
        return ext == ".pdf"

    def stem_lower(a):
        return os.path.splitext((a.get("File_Name") or ""))[0].strip().lower()

    def fname_lower(a):
        return (a.get("File_Name") or "").strip().lower()

    # FIRST: Try to find standalone signature image (original behavior)
    image_att = next(
        (
            a for a in data
            if is_image_by_ext(a)
            and stem_lower(a).startswith(lead)
            and (stem_lower(a).endswith("_signature") or stem_lower(a).endswith("-signature"))
        ),
        None
    )

    if image_att:
        print(f"[debug] Found standalone signature image: {image_att.get('File_Name')}", flush=True)
        return _download_attachment(lead_id, image_att)

    print(f"[debug] No standalone signature image found for lead_id={lead_id}", flush=True)

    # FALLBACK: Try to extract signature from retainer agreement PDF
    if not fitz:
        print(f"[debug] PyMuPDF not available, skipping PDF extraction", flush=True)
        return None

    # Look for PDFs with retainer agreement keywords OR lead ID OR client names
    retainer_keywords = ['retainer_agreement', 'retainer-agreement', 'retaineragreement', 'retainer agreement', 'retainer', 'agreement']

    # Add client name variations
    name_keywords = []
    if first_name:
        clean_first = first_name.strip().lower()
        if clean_first:
            name_keywords.extend([
                clean_first,
                clean_first.replace(' ', '_'),
                clean_first.replace(' ', '-'),
                clean_first.replace(' ', '')
            ])
    
    if last_name:
        clean_last = last_name.strip().lower()
        if clean_last:
            name_keywords.extend([
                clean_last,
                clean_last.replace(' ', '_'),
                clean_last.replace(' ', '-'),
                clean_last.replace(' ', '')
            ])

    pdf_att = next(
        (
            a for a in data
            if is_pdf_by_ext(a)
            and (
                any(keyword in fname_lower(a) for keyword in retainer_keywords) or 
                lead in fname_lower(a) or
                any(name in fname_lower(a) for name in name_keywords if name)
            )
        ),
        None
    )

    if not pdf_att:
        search_terms = retainer_keywords + [lead] + [name for name in name_keywords if name]
        print(f"[debug] No suitable PDF found for lead_id={lead_id} (searched for: {', '.join(search_terms)})", flush=True)
        return None

    print(f"[debug] Found PDF: {pdf_att.get('File_Name')}, attempting signature extraction (matched retainer keywords, lead ID, or client name)", flush=True)
    
    return _extract_signature_from_pdf(lead_id, pdf_att)

def _download_attachment(lead_id: str, attachment: dict) -> Optional[Tuple[BytesIO, str]]:
    """Download an attachment and return as BytesIO stream."""
    import os
    import requests
    
    att_id = attachment["id"]
    fname = (attachment.get("File_Name") or "")
    ext = os.path.splitext(fname)[1].lower() or ".png"

    # DOWNLOAD BINARY
    dl_url = f"https://www.zohoapis.com/crm/v7/Leads/{lead_id}/Attachments/{att_id}"
    dr = requests.get(dl_url, headers=zoho_headers(), stream=True, timeout=60)
    if dr.status_code != 200:
        print(f"[debug] download failed for {lead_id} att_id={att_id}: {dr.status_code}", flush=True)
        return None

    bio = BytesIO(dr.content)
    bio.seek(0)
    return bio, ext


# def _extract_signature_from_pdf(lead_id: str, pdf_attachment: dict) -> Optional[Tuple[BytesIO, str]]:
#     """Extract signature image from a PDF attachment."""
#     import fitz
#     from io import BytesIO
    
#     # First download the PDF
#     pdf_stream_result = _download_attachment(lead_id, pdf_attachment)
#     if not pdf_stream_result:
#         return None
    
#     pdf_stream, _ = pdf_stream_result
    
#     try:
#         # Open PDF from BytesIO
#         pdf_doc = fitz.open(stream=pdf_stream.read(), filetype="pdf")
        
#         print(f"[debug] PDF has {len(pdf_doc)} pages, searching for signature images", flush=True)
        
#         # Look through all pages for images
#         for page_num in range(len(pdf_doc)):
#             page = pdf_doc.load_page(page_num)
#             image_list = page.get_images()
            
#             if not image_list:
#                 continue
                
#             print(f"[debug] Page {page_num + 1} has {len(image_list)} images", flush=True)
            
#             # Extract each image and check if it could be a signature
#             for img_index, img in enumerate(image_list):
#                 try:
#                     # Get image data
#                     xref = img[0]  # xref number
#                     base_image = pdf_doc.extract_image(xref)
#                     image_bytes = base_image["image"]
#                     image_ext = base_image["ext"]
                    
#                     # Convert to standard extensions
#                     if image_ext == "jpeg":
#                         image_ext = "jpg"
#                     elif image_ext not in ["png", "jpg"]:
#                         image_ext = "png"  # default fallback
                    
#                     # Basic heuristics to identify potential signatures:
#                     # 1. Image should be reasonably sized (not too small, not too large)
#                     # 2. Prefer images from later pages (signatures often at end)
#                     # 3. Could add more sophisticated checks here
                    
#                     image_size = len(image_bytes)
#                     if image_size < 1000:  # Skip very small images (likely icons/decorations)
#                         continue
#                     if image_size > 5 * 1024 * 1024:  # Skip very large images (likely full page scans)
#                         continue
                    
#                     print(f"[debug] Found potential signature image on page {page_num + 1}, "
#                           f"image {img_index + 1}, size: {image_size} bytes", flush=True)
                    
#                     # For now, return the first reasonable image found
#                     # You could enhance this logic to be more selective
#                     bio = BytesIO(image_bytes)
#                     bio.seek(0)
#                     pdf_doc.close()
#                     return bio, f".{image_ext}"
                    
#                 except Exception as e:
#                     print(f"[debug] Error extracting image {img_index} from page {page_num}: {e}", flush=True)
#                     continue
        
#         pdf_doc.close()
#         print(f"[debug] No suitable signature images found in PDF", flush=True)
#         return None
        
#     except Exception as e:
#         print(f"[debug] Error processing PDF for lead_id={lead_id}: {e}", flush=True)
#         return None


def _extract_signature_from_pdf(lead_id: str, pdf_attachment: dict) -> Optional[Tuple[BytesIO, str]]:
    """Extract signature image from a PDF attachment."""
    import fitz
    from io import BytesIO
    from PIL import Image
    
    # First download the PDF
    pdf_stream_result = _download_attachment(lead_id, pdf_attachment)
    if not pdf_stream_result:
        return None
    
    pdf_stream, _ = pdf_stream_result
    
    try:
        # Open PDF from BytesIO
        pdf_doc = fitz.open(stream=pdf_stream.read(), filetype="pdf")
        
        print(f"[debug] PDF has {len(pdf_doc)} pages, searching for signature images", flush=True)
        
        # Look through all pages for images
        for page_num in range(len(pdf_doc)):
            page = pdf_doc.load_page(page_num)
            image_list = page.get_images()
            
            if not image_list:
                continue
                
            print(f"[debug] Page {page_num + 1} has {len(image_list)} images", flush=True)
            
            # Extract each image and check if it could be a signature
            for img_index, img in enumerate(image_list):
                try:
                    # Get image data
                    xref = img[0]  # xref number
                    base_image = pdf_doc.extract_image(xref)
                    image_bytes = base_image["image"]
                    image_ext = base_image["ext"]
                    
                    # Convert to standard extensions
                    if image_ext == "jpeg":
                        image_ext = "jpg"
                    elif image_ext not in ["png", "jpg"]:
                        image_ext = "png"  # default fallback
                    
                    # Basic heuristics to identify potential signatures
                    image_size = len(image_bytes)
                    if image_size < 1000:  # Skip very small images (likely icons/decorations)
                        continue
                    if image_size > 5 * 1024 * 1024:  # Skip very large images (likely full page scans)
                        continue
                    
                    print(f"[debug] Found potential signature image on page {page_num + 1}, "
                          f"image {img_index + 1}, size: {image_size} bytes", flush=True)
                    
                    # NEW: Check if image needs color inversion (dark background signatures)
                    test_img = Image.open(BytesIO(image_bytes))
                    
                    # Convert to grayscale to check average brightness
                    gray_img = test_img.convert('L')
                    avg_brightness = sum(gray_img.getdata()) / len(gray_img.getdata())
                    
                    # If image is mostly dark (avg brightness < 128), invert it
                    if avg_brightness < 128:
                        print(f"[debug] Dark signature detected (brightness: {avg_brightness:.1f}), inverting colors", flush=True)
                        # Invert the entire image
                        if test_img.mode == 'RGB':
                            inverted = Image.eval(test_img, lambda x: 255 - x)
                        else:
                            inverted = Image.eval(test_img.convert('RGB'), lambda x: 255 - x)
                        
                        # Convert back to bytes
                        inverted_stream = BytesIO()
                        inverted.save(inverted_stream, format='PNG')
                        img_stream = inverted_stream
                    else:
                        img_stream = BytesIO(image_bytes)
                    
                    img_stream.seek(0)
                    pdf_doc.close()
                    return img_stream, f".{image_ext}"
                    
                except Exception as e:
                    print(f"[debug] Error extracting image {img_index} from page {page_num}: {e}", flush=True)
                    continue
        
        pdf_doc.close()
        print(f"[debug] No suitable signature images found in PDF", flush=True)
        return None
        
    except Exception as e:
        print(f"[debug] Error processing PDF for lead_id={lead_id}: {e}", flush=True)
        return None    

def debug_list_signature_candidates(lead_id: str):
    """
    Print candidate attachment names/content-types for this lead (top 10).
    """
    list_url = f"https://www.zohoapis.com/crm/v7/Leads/{lead_id}/Attachments?fields=id,File_Name,Content_Type,Created_Time"
    lr = requests.get(list_url, headers=zoho_headers(), timeout=60)
    # if lr.status_code != 200:
    #     print(f"[debug] attachments list failed for {lead_id}: {lr.status_code} {lr.text[:200]}", flush=True)
    #     return []
    data = lr.json().get("data", []) or []
    items = [(a.get("File_Name",""), a.get("Content_Type",""), a.get("id","")) for a in data[:10]]
    # print(f"[debug] lead_id={lead_id} top {len(items)} attachments: "
    #       f"{[f'{n} ({ct})' for n, ct, _ in items]}", flush=True)
    return items


# ----------
# OCR HELPER
# ----------
def _ocr_signature_text(sig_stream: Optional[BytesIO]) -> Optional[str]:
    """
    Try to extract legible text from the signature image.
    Returns a normalized text string or None on failure/low confidence.
    """
    if not sig_stream:
        return None
    try:
        sig_stream.seek(0)
        img = Image.open(sig_stream).convert("L")  # grayscale

        # Preprocess: increase contrast, denoise a bit, binarize
        img = ImageOps.autocontrast(img)
        img = img.filter(ImageFilter.MedianFilter(size=3))
        # simple adaptive-ish threshold: try Otsu-like via histogram midpoint
        hist = img.histogram()
        total = sum(hist)
        cumsum, thresh = 0, 128
        for i, h in enumerate(hist):
            cumsum += h
            if cumsum >= total / 2:
                thresh = i
                break
        img = img.point(lambda x: 255 if x > thresh else 0, mode="1")

        # Upscale to help OCR if small
        w, h = img.size
        if max(w, h) < 600:
            scale = max(1.0, 600 / max(w, h))
            img = img.resize((int(w * scale), int(h * scale)))

        # OCR with word-level confidence
        data = pytesseract.image_to_data(img, output_type=pytesseract.Output.DICT, config="--psm 6")
        words, confs, lines = data.get("text", []), data.get("conf", []), data.get("line_num", [])
        pairs = []
        for t, c, ln in zip(words, confs, lines):
            try:
                c = float(c)
            except Exception:
                c = -1.0
            t = (t or "").strip()
            if t and c >= 55:  # keep medium+ confidence words
                pairs.append((ln, t))

        if not pairs:
            return None

        # Reconstruct by lines
        line_map = {}
        for ln, t in pairs:
            line_map.setdefault(ln, []).append(t)
        lines_sorted = [" ".join(line_map[k]) for k in sorted(line_map.keys())]
        text = " / ".join(s.strip() for s in lines_sorted if s.strip())

        # Basic cleanup & bounds
        text = text.strip()
        if not text:
            return None
        # Avoid absurdly long/short
        if len(text) < 2 or len(text) > 80:
            return None
        return text
    except Exception as e:
        print(f"[ocr] failed: {e}", flush=True)
        return None


# ------------------------
# PREPROCESS THE SIGNATURE
# ------------------------
def preprocess_signature_image(
    sig_stream: Optional[BytesIO],
    *,
    width_in: float = 1.8,
    dpi: int = 300,
    pad_px: int = 12,               # padding after crop
    bg_brightness_thr: int = 245,   # 0..255: lower -> more aggressive crop
    color_delta_thr: int = 15,      # >15 away from pure white counts as ink
    alpha_thr: int = 10,            # alpha > 10 counts as visible ink
    min_box_px: int = 24,           # ignore tiny noise blobs
    min_height_in: float = 0.45,    # enforce a readable minimum physical height
    max_height_in: Optional[float] = None,
    debug: bool = False,
) -> BytesIO:
    """
    1) Build a robust foreground mask using alpha + brightness + distance-from-white.
    2) Crop to ink bounding box (with padding).
    3) Resize to fixed physical width; enforce a minimum physical height for readability.
    Returns PNG bytes ready for docx add_picture.
    """
    sig_stream.seek(0)
    img = Image.open(sig_stream).convert("RGBA")

    # Force white background immediately after opening
    if img.mode in ('RGBA', 'LA'):
        white_bg = Image.new('RGB', img.size, (255, 255, 255))
        white_bg.paste(img, mask=img.split()[-1] if img.mode == 'RGBA' else None)
        img = white_bg.convert('RGBA')

    arr = np.array(img)  # H x W x 4 (RGBA)

    # Split channels
    R = arr[..., 0].astype(np.int16)
    G = arr[..., 1].astype(np.int16)
    B = arr[..., 2].astype(np.int16)
    A = arr[..., 3].astype(np.int16)

    # Brightness (luma) 0..255
    # Use integer math to avoid float noise
    brightness = (299*R + 587*G + 114*B) // 1000

    # Distance from white (max channel distance)
    dist_white = np.maximum.reduce((np.abs(R-255), np.abs(G-255), np.abs(B-255)))

    # Foreground mask:
    # - visible alpha
    # - and either darker than near-white OR notably non-white in any channel
    fg = (A > alpha_thr) & ((brightness < bg_brightness_thr) | (dist_white > color_delta_thr))

    # Bounding box
    ys, xs = np.where(fg)
    if ys.size == 0 or xs.size == 0:
        # No clear ink detected: fall back to full image (don’t crop)
        if debug: print("[sig] no foreground detected; skipping crop", flush=True)
        cropped = img
    else:
        top, left = int(ys.min()), int(xs.min())
        bottom, right = int(ys.max()), int(xs.max())
        if (right - left) < min_box_px or (bottom - top) < min_box_px:
            if debug: print("[sig] tiny bbox; skipping crop", flush=True)
            cropped = img
        else:
            # add padding and clamp
            left  = max(left - pad_px, 0)
            top   = max(top - pad_px, 0)
            right = min(right + pad_px, img.width - 1)
            bottom= min(bottom + pad_px, img.height - 1)
            cropped = img.crop((left, top, right + 1, bottom + 1))

    # Resize to fixed physical width
    target_w_px = max(1, int(round(width_in * dpi)))
    w, h = cropped.size
    scale_w = target_w_px / float(w)
    new_w = target_w_px
    new_h = max(1, int(round(h * scale_w)))

    # Enforce minimum physical height (prevents ultra-flat signatures)
    min_h_px = int(round(min_height_in * dpi))
    if new_h < min_h_px:
        scale_h = min_h_px / float(h)
        new_h = min_h_px
        new_w = max(1, int(round(w * scale_h)))  # keep aspect

    # Optional clamp by max height
    if max_height_in is not None:
        max_h_px = int(round(max_height_in * dpi))
        if new_h > max_h_px:
            scale_h2 = max_h_px / float(h)
            new_h = max_h_px
            new_w = max(1, int(round(w * scale_h2)))

    resized = cropped.resize((new_w, new_h), Image.LANCZOS)

    # # Light cleanup, and drop alpha safely to RGB before saving
    # if resized.mode == "RGBA":
    #     bg = Image.new("RGB", resized.size, (255, 255, 255))
    #     bg.paste(resized, mask=resized.getchannel("A"))
    #     resized = bg


    # Light cleanup, and drop alpha safely to RGB before saving
    if resized.mode == "RGBA":
        # Create white background
        bg = Image.new("RGB", resized.size, (255, 255, 255))
        # Try normal paste first
        try:
            bg.paste(resized, mask=resized.getchannel("A"))
            resized = bg
        except:
            # Fallback: convert RGBA to RGB without alpha compositing
            rgba_array = np.array(resized)
            rgb_array = rgba_array[:, :, :3]  # Drop alpha channel
            resized = Image.fromarray(rgb_array, 'RGB')
        resized = ImageOps.autocontrast(resized)

    out = BytesIO()
    resized.save(out, format="PNG", optimize=True)
    out.seek(0)
    return out


# ----------------------------------
# FETCH CAMPAIGN NAMES FROM ZOHO API
# ----------------------------------
def fetch_campaign_names(
        case_approach: str,
        fields: str = "Name",
        per_page: int = 200,
        page: int = 1
    ) -> List[str]:
    """
    Fetch campaign names from Zoho CRM Campaign_Lists module filtered by Case_Approach.
    
    Args:
        case_approach: e.g. "Mass Arbitration"
        fields: which fields to return (default both Name and Clio_Campaign_Name)
        per_page: records per page (max 200 in Zoho API)
        page: page number
    
    Returns:
        List of campaign names (from 'Name' field by default).
    """
    access_token = get_access_token()  # already in helper.py
    url = "https://www.zohoapis.com/crm/v8/Campaign_Lists/search"
    headers = {"Authorization": f"Zoho-oauthtoken {access_token}"}
    params = {
        "criteria": f"Case_Approach:equals:{case_approach}",
        "fields": fields,
        "per_page": per_page,
        "page": page,
    }

    r = requests.get(url, headers=headers, params=params, timeout=60)
    if r.status_code != 200:
        raise RuntimeError(f"Campaign fetch failed {r.status_code}: {r.text[:300]}")

    data = r.json().get("data", []) or []
    # adjust here if you want Clio_Campaign_Name instead of Name
    return [rec.get("Name") for rec in data if rec.get("Name")]


