from io import BytesIO
from typing import Optional, Union, Tuple, Dict, Any, List
import os
import zipfile
import tempfile
import pandas as pd

from docx import Document
from docx.shared import Inches


from notice_generation.api_service.cleaner_logic import (
    auto_rename_columns,
    process_data,
    _reorder_raw_columns,
)

from notice_generation.api_service.helper import (
    fetch_zoho_data, 
    fetch_zoho_signatures, 
    zoho_headers, 
    extract_lead_id_from_row, 
    debug_list_signature_candidates,
    preprocess_signature_image
)
    
from notice_generation.api_service.utils_pdf import convert_docx_to_pdf

import threading
PDF_CONVERT_LOCK = threading.Lock()

SIGNATURE_PLACEHOLDER = "<<CLAIMANT_SIGNATURE>>"

# OCR Libraries
from PIL import Image, ImageOps, ImageFilter
import pytesseract
from docx.shared import Inches, Pt


# -------------------------
# LOAD THE NOTICE TEMPLATE
# -------------------------
def _load_template_doc(template_path, template_bytes):
    if template_bytes:
        return Document(BytesIO(template_bytes))
    if template_path and os.path.exists(template_path):
        return Document(template_path)
    raise ValueError(f"No valid template provided. Path={template_path!r}")


# -------------------------
# REPLACE TEXT IN PARAGRAPH
# -------------------------
def replace_text_in_paragraph(paragraph, placeholder_map: Dict[str, str]):
    full = "".join(run.text for run in paragraph.runs)
    new_full = full
    for ph, val in placeholder_map.items():
        if ph in new_full:
            new_full = new_full.replace(ph, val)
    if new_full != full:
        for run in paragraph.runs:
            run.text = ""
        if paragraph.runs:
            paragraph.runs[0].text = new_full
        else:
            paragraph.add_run(new_full)

# ---------------------
# REPLACE TEXT IN TABLE
# ---------------------
def replace_text_in_table(table, placeholder_map: Dict[str, str]):
    for row in table.rows:
        for cell in row.cells:
            for para in cell.paragraphs:
                replace_text_in_paragraph(para, placeholder_map)


# ----------------
# INSERT SIGNATURE
# ----------------
def insert_signature_stream(
    doc: Document,
    sig_stream: Optional[BytesIO],
    image_width_in: float = 1.8,
) -> bool:
    """
    Insert signature image at SIGNATURE_PLACEHOLDER.
    Preprocesses: crops whitespace, rescales to fixed width (for readability).
    Returns True if something was inserted.
    """
    if not sig_stream:
        return False

    processed = preprocess_signature_image(
        sig_stream,
        width_in=image_width_in,
        dpi=300,
        pad_px=12,
        bg_brightness_thr=245,  # helper’s name
        min_box_px=24,
        min_height_in=0.45,     # keeps very flat sigs readable
        debug=True,
    )
    
    def _replace_in_para(para) -> bool:
        text = "".join(r.text for r in para.runs)
        if SIGNATURE_PLACEHOLDER not in text:
            return False

        before, _, after = text.partition(SIGNATURE_PLACEHOLDER)
        for r in para.runs:
            r.text = ""

        if before:
            para.add_run(before)

        para.add_run().add_picture(processed, width=Inches(image_width_in))

        if after:
            para.add_run(after)
        return True

    # Try paragraphs, then tables
    for p in doc.paragraphs:
        if _replace_in_para(p):
            return True
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    if _replace_in_para(p):
                        return True
    return False


# ---------
# SAFE NAME
# ---------
def _safe_name(value: str) -> str:
    return "".join(ch if ch.isalnum() or ch in ("-", "_") else "_" for ch in value).strip("_")


# ---------------
# PLACEHOLDER MAP
# ---------------
def placeholder_map_from_row(row: pd.Series) -> Dict[str, str]:
    """
    Build placeholders from row.
    Bonus: for any column with underscores, also create a space-variant alias.
    e.g., <<Unique_Data>> and <<Unique Data>> both get filled.
    """
    mapping: Dict[str, str] = {}
    for col in row.index:
        val = "" if pd.isna(row[col]) else str(row[col])
        key = f"<<{col}>>"
        mapping[key] = val

        if "_" in col:
            alias = f"<<{col.replace('_', ' ')}>>"
            mapping.setdefault(alias, val)

        if " " in col:
            alias2 = f"<<{col.replace(' ', '_')}>>"
            mapping.setdefault(alias2, val)
    return mapping


# ------------------------
# RENDER PDFs FOR EACH ROW
# ------------------------
def render_notice_pdf_for_row(
    row: pd.Series,
    template_path: Optional[str],
    template_bytes: Optional[bytes],
    sig_stream: Optional[BytesIO],
    out_dir: str
) -> Optional[str]:
    
    """
    Fill a DOCX template with row values, insert signature image stream at the
    placeholder, convert to PDF, and return the output file path. Falls back
    to returning a DOCX path if PDF conversion isn't available.

    Args:
        row:           A pandas Series representing one cleaned record.
        template_path: Path to the DOCX template on disk.
        sig_stream:    BytesIO of the signature image (or None).
        out_dir:       Directory to write temporary/doc output files.
        signature_placeholder: Placeholder text inside the template.

    Returns:
        Absolute path to the generated PDF (preferred) or DOCX (fallback).
        Returns None on hard failure to save.
    """
    # print(f"[dbg] template_path={template_path!r}, template_bytes={None if template_bytes is None else len(template_bytes)}", flush=True)

    # doc = Document(template_path)
    doc = _load_template_doc(template_path, template_bytes)

    # REPLACE PLACEHOLDERS
    ph_map = placeholder_map_from_row(row)
    for p in doc.paragraphs:
        replace_text_in_paragraph(p, ph_map)
    for t in doc.tables:
        replace_text_in_table(t, ph_map)

    # INSERT SIGNATURE (FROM ZOHO, VIA HELPER)
    # insert_signature_stream(doc, sig_stream)

    inserted = insert_signature_stream(doc, sig_stream)
    if not inserted:
        print("[debug] signature placeholder not found or no image stream for this row", flush=True)



    # FILE NAMING
    first = _safe_name(str(row.get("First Name", "")).strip().replace(" ", "_"))
    last = _safe_name(str(row.get("Last Name", "")).strip().replace(" ", "_"))
    uniq = _safe_name(str(row.get("Unique Data", row.get("Unique_Data", ""))).strip().replace(" ", "_"))
    base = "_".join([x for x in (first, last, uniq) if x]).strip("_") or "notice"

    rid = str(row.get("id", row.get("Id", row.get("Record Id", row.get("Record_Id", "")) )) or "")
    rid = rid.replace("zcrm_", "")
    if rid.endswith(".0"):  # normalize if it came in as float-like
        rid = rid[:-2]
    suffix = f"_{rid[-6:]}" if rid else ""
    base = f"{base}{suffix}"


    tmp_docx = os.path.join(out_dir, f"{base}.docx")
    out_pdf = os.path.join(out_dir, f"{base}.pdf")

    # ENSURE THE FOLDER EXISTS
    os.makedirs(out_dir, exist_ok=True)

    doc.save(tmp_docx)

    
    try:
        with PDF_CONVERT_LOCK:      # SERIALIZE WORD/PREVIEW ON LOCAL
            convert_docx_to_pdf(tmp_docx, out_pdf)
        
        # Check if PDF was actually created
        if os.path.exists(out_pdf):
            try: 
                os.remove(tmp_docx)
            except Exception: 
                pass
            return out_pdf
        else:
            # PDF conversion failed, return DOCX
            return tmp_docx
        
    except Exception:
        return tmp_docx


# ---------------------
# GENERATE THE ZIP FILE
# ---------------------
def generate_notices_zip(
    reference_df: pd.DataFrame,
    campaign_name: str,
    selected_statuses: Optional[List[str]] = None,
    tag_exclude: str = "Duplicate Record",
    notice_sent: str = "false",
    template_path: Optional[str] = None,
    template_bytes: Optional[bytes] = None,
    input_df: Optional[pd.DataFrame] = None,     # NEW: pre-loaded data (skips Zoho fetch)
) -> BytesIO:

    """
    End-to-end: fetch Zoho (or use input_df) → clean → fetch signatures (via Record Id) →
    generate notices → return a ZIP (cleaned workbook + PDFs). All in-memory, with a
    short-lived temp dir for docx->pdf.
    """

    #1 - FETCH FROM ZOHO OR USE UPLOADED DATA
    if input_df is not None:
        raw_df = input_df.copy()
    else:
        raw_df = fetch_zoho_data(
            selected_statuses=selected_statuses or [],
            campaign_name=campaign_name,
            tag_exclude=tag_exclude,
            notice_sent=notice_sent
        )

    #2 - IF EMPTY, STILL RETURN A SMALL ZIP WITH EMPTY CLEANED WORKBOOK
    if raw_df is None or raw_df.empty:
        clean_df = pd.DataFrame()
        flagged_df = pd.DataFrame()
        buf_zip = BytesIO()
        with zipfile.ZipFile(buf_zip, "w", zipfile.ZIP_DEFLATED) as zf:
            xls = BytesIO()
            with pd.ExcelWriter(xls, engine="openpyxl") as w:
                clean_df.to_excel(w, index=False, sheet_name="CleanedData")
                flagged_df.to_excel(w, index=False, sheet_name="FlaggedData")
            xls.seek(0)
            zf.writestr(f"cleaned_{campaign_name.lower()}.xlsx", xls.read())
        buf_zip.seek(0)
        return buf_zip

    #3 - RENAME TO EXPECTED SCHEMA AND CLEAN DATA (YOUR LOGIC UNCHANGED)
    raw_df = auto_rename_columns(raw_df)
    clean_df, flagged_df = process_data(raw_df, reference_df)

    # #4 - GENERATE NOTICES ONLY FOR CLEANED ROWS
    # with tempfile.TemporaryDirectory() as tmpdir:
    #     pdf_paths = []

    #     total = len(clean_df)

    #     for idx, row in clean_df.iterrows():
    #         print(f"Generating notice for {idx+1}/{total}", flush=True)

    #         lead_id = extract_lead_id_from_row(row)
    #         if lead_id:
    #             # DEBUG: list attachment names for first 10 leads
    #             if idx < 10:
    #                 debug_list_signature_candidates(lead_id)

    #             sig_stream = None
    #             got = fetch_zoho_signatures(lead_id)
    #             if got:
    #                 sig_stream, _ = got
    #             else:
    #                 print(f"[debug] STRICT match not found for {lead_id}_Signature", flush=True)
    #         else:
    #             print(f"[debug] No Record Id in cleaned row (index={idx})", flush=True)

    #         pdf_path = render_notice_pdf_for_row(row, template_path, template_bytes, sig_stream, tmpdir)

    #         if pdf_path:
    #             pdf_paths.append(pdf_path)

    #4 - GENERATE NOTICES ONLY FOR CLEANED ROWS WITH SIGNATURES
    with tempfile.TemporaryDirectory() as tmpdir:
        pdf_paths = []
        failed_records = []  # NEW: Track signature failures
        
        total = len(clean_df)

        for idx, row in clean_df.iterrows():
            print(f"Processing {idx+1}/{total}", flush=True)

            lead_id = extract_lead_id_from_row(row)
            failure_reason = ""
            
            if lead_id:
                # DEBUG: list attachment names for first 10 leads
                if idx < 10:
                    debug_list_signature_candidates(lead_id)

                sig_stream = None
                got = fetch_zoho_signatures(lead_id)
                if got:
                    sig_stream, _ = got
                else:
                    failure_reason = "No signature file found matching naming pattern"
                    print(f"[debug] {failure_reason} for {lead_id}", flush=True)
            else:
                failure_reason = "No Record Id found in cleaned row"
                print(f"[debug] {failure_reason} (index={idx})", flush=True)

            # Only try to render if we have a signature stream
            if sig_stream:
                pdf_path = render_notice_pdf_for_row(
                    row, template_path, template_bytes, sig_stream, tmpdir
                )
                
                if pdf_path:  # Successfully generated with signature
                    pdf_paths.append(pdf_path)
                    print(f"[success] Generated notice with signature for {idx+1}/{total}", flush=True)
                    continue  # Skip the failure tracking below
                else:
                    failure_reason = failure_reason or "PDF generation failed despite having signature"
            else:
                # No signature stream available
                pass  # failure_reason already set above

            # Track the failure
            failed_record = {
                'Lead_ID': lead_id or 'N/A',
                'First_Name': row.get('First_Name', ''),
                'Last_Name': row.get('Last_Name', ''),
                'Email': row.get('Email', ''),
                'Unique_Data': row.get('Unique_Data', ''),
                'Failure_Reason': failure_reason or "Unknown error",
                'Row_Index': idx + 1
            }
            failed_records.append(failed_record)
            print(f"[skip] No signature for {idx+1}/{total}: {failure_reason}", flush=True)

            # if signature_inserted and pdf_path:
            #     pdf_paths.append(pdf_path)
            #     print(f"[success] Generated notice with signature for {idx+1}/{total}", flush=True)
            # else:
            #     # NEW: Track the failure
            #     final_reason = render_failure or failure_reason or "Unknown error"
            #     failed_record = {
            #         'Lead_ID': lead_id or 'N/A',
            #         'First_Name': row.get('First_Name', ''),
            #         'Last_Name': row.get('Last_Name', ''),
            #         'Email': row.get('Email', ''),
            #         'Unique_Data': row.get('Unique_Data', ''),
            #         'Failure_Reason': final_reason,
            #         'Row_Index': idx + 1
            #     }
            #     failed_records.append(failed_record)
            #     print(f"[skip] No signature for {idx+1}/{total}: {final_reason}", flush=True)

                

    # #5 - BUILD IN-MEMORY ZIP: CLEANED WORKBOOK + ALL PDFS/DOCXS
    #     zip_buf = BytesIO()
    #     with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
            
    #         # CLEANED WORKBOOK
    #         excel_buf = BytesIO()
    #         with pd.ExcelWriter(excel_buf, engine="openpyxl") as w:
    #             clean_df.to_excel(w, index=False, sheet_name="CleanedData")
    #             flagged_df.to_excel(w, index=False, sheet_name="FlaggedData")
    #         excel_buf.seek(0)
    #         zf.writestr(f"cleaned_{campaign_name.lower()}.xlsx", excel_buf.read())

    #         # RAW WORKBOOK
    #         raw_buf = BytesIO()
    #         with pd.ExcelWriter(raw_buf, engine="openpyxl") as w:
    #             raw_df.to_excel(w, index=False, sheet_name="RawData")
    #         raw_buf.seek(0)
    #         zf.writestr(f"raw_{campaign_name.lower()}.xlsx", raw_buf.read())


    #         # NOTICES
    #         for path in pdf_paths:
    #             arcname = f"notices/{os.path.basename(path)}"
    #             with open(path, "rb") as f:
    #                 zf.writestr(arcname, f.read())

    #     zip_buf.seek(0)
    #     return zip_buf
    
    #5 - BUILD IN-MEMORY ZIP: CLEANED WORKBOOK + SUCCESSFUL PDFS + FAILED RECORDS
#5 - BUILD IN-MEMORY ZIP: CLEANED WORKBOOK + SUCCESSFUL PDFS + STANDALONE MISSING SIGNATURES EXCEL
        zip_buf = BytesIO()
        with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
            
            # CLEANED WORKBOOK (no missing signatures sheet)
            excel_buf = BytesIO()
            with pd.ExcelWriter(excel_buf, engine="openpyxl") as w:
                clean_df.to_excel(w, index=False, sheet_name="CleanedData")
                flagged_df.to_excel(w, index=False, sheet_name="FlaggedData")
            excel_buf.seek(0)
            zf.writestr(f"cleaned_{campaign_name.lower()}.xlsx", excel_buf.read())

            # RAW WORKBOOK
            raw_df = _reorder_raw_columns(raw_df)
            raw_buf = BytesIO()
            with pd.ExcelWriter(raw_buf, engine="openpyxl") as w:
                raw_df.to_excel(w, index=False, sheet_name="RawData")
            raw_buf.seek(0)
            zf.writestr(f"raw_{campaign_name.lower()}.xlsx", raw_buf.read())

            # STANDALONE MISSING SIGNATURES EXCEL
            if failed_records:
                missing_sigs_buf = BytesIO()
                failed_df = pd.DataFrame(failed_records)
                with pd.ExcelWriter(missing_sigs_buf, engine="openpyxl") as w:
                    failed_df.to_excel(w, index=False, sheet_name="MissingSignatures")
                missing_sigs_buf.seek(0)
                zf.writestr(f"missing_signatures_{campaign_name.lower()}.xlsx", missing_sigs_buf.read())

            # SUCCESSFUL NOTICES ONLY
            for path in pdf_paths:
                arcname = f"notices/{os.path.basename(path)}"
                with open(path, "rb") as f:
                    zf.writestr(arcname, f.read())

        # Summary logging
        print(f"[summary] Generated {len(pdf_paths)} notices with signatures", flush=True)
        print(f"[summary] {len(failed_records)} records skipped due to missing signatures", flush=True)
        if failed_records:
            print(f"[summary] Missing signatures saved to: missing_signatures_{campaign_name.lower()}.xlsx", flush=True)
        
        zip_buf.seek(0)
        return zip_buf