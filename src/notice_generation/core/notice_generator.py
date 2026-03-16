# IMPORTING LIBRARIES
from docx import Document
from docx.shared import Inches
from docx2pdf import convert
import pandas as pd
import os
from tqdm import tqdm

# CONFIGURATION
TEMPLATE_PATH = r"C:\Users\Morris\CodeLab\artificial-intelligence\report_notice_generation\src\notice_generation\core\RetailMeNot.docx"
EXCEL_PATH = r"C:\Users\Morris\CodeLab\artificial-intelligence\report_notice_generation\src\notice_generation\core\RetailMeNot.xlsx"
SIGNATURE_FOLDER = r"C:\Users\Morris\CodeLab\artificial-intelligence\report_notice_generation\src\notice_generation\core\RetailMeNot"
OUTPUT_FOLDER = "output_folder"
SIGNATURE_PLACEHOLDER = "<<CLAIMANT_SIGNATURE>>"

# HELPER FUNCTIONS FOR REPLACING TEXT (WITH FORMATTING PRESERVED)
def replace_text_in_paragraph(paragraph, placeholder_map):
    full_text = ''.join(run.text for run in paragraph.runs)
    for placeholder, value in placeholder_map.items():
        if placeholder in full_text:
            full_text = full_text.replace(placeholder, value)

    if full_text != ''.join(run.text for run in paragraph.runs):
        # CLEAR ALL RUNS AND REINSERT AS A SINGLE RUN
        for run in paragraph.runs:
            run.text = ''
        paragraph.runs[0].text = full_text


def replace_text_in_table(table, placeholder_map):
    for row in table.rows:
        for cell in row.cells:
            for para in cell.paragraphs:
                replace_text_in_paragraph(para, placeholder_map)
# ------------------------------------------------------------------
from PIL import Image, ImageOps, ImageFilter
import numpy as np
from io import BytesIO

from PIL import Image, ImageOps, ImageFilter
import numpy as np
from io import BytesIO

def preprocess_signature_image(
    sig_stream: BytesIO,
    *,
    width_in: float = 1.8,
    dpi: int = 300,
    autocrop: bool = True,
    bg_brightness_thr: int = 245,  # Brightness threshold to detect foreground
    pad_px: int = 12,              # Padding to apply after cropping
    min_box_px: int = 24,          # Minimum bounding box size to consider (for noise)
    debug: bool = False,           # Debug flag to print info about cropping
) -> BytesIO:
    """
    Preprocess signature image by cropping whitespace, resizing to fixed width, 
    and preparing it for insertion into the DOCX template.
    """
    sig_stream.seek(0)
    img = Image.open(sig_stream).convert("RGBA")  # Convert to RGBA to handle transparency

    img_width, img_height = img.size

    # ---- Auto-crop by luminance (foreground detection) ----
    if autocrop:
        # Convert to grayscale to measure brightness
        lum = img.convert("L")
        
        # Enhance contrast and reduce noise
        lum = ImageOps.autocontrast(lum)
        lum = lum.filter(ImageFilter.MedianFilter(size=3))

        # Generate binary mask (foreground vs background)
        mask = lum.point(lambda x: 0 if x >= bg_brightness_thr else 255, mode="1")
        bbox = mask.getbbox()  # Get bounding box of the non-white pixels

        if bbox:
            l, t, r, b = bbox
            # Skip very small bounding boxes (likely noise)
            if (r - l) >= min_box_px and (b - t) >= min_box_px:
                # Add padding around the detected signature region
                l = max(l - pad_px, 0)
                t = max(t - pad_px, 0)
                r = min(r + pad_px, img_width)
                b = min(b + pad_px, img_height)
                img = img.crop((l, t, r, b))

        # Debug: Check the bounding box and new image size
        if debug:
            print(f"[debug] Bounding Box: {bbox}, Cropped image size: {img.size}", flush=True)

    # ---- Resize to fixed width (keeping aspect ratio) ----
    target_w_px = int(round(width_in * dpi))  # Target pixel width based on physical width
    w, h = img.size
    scale = target_w_px / float(w)
    target_h_px = int(round(h * scale))

    # Resize using the best resampling filter for quality
    img = img.resize((target_w_px, target_h_px), Image.LANCZOS)

    # ---- Ensure image is in RGB for DOCX (since DOCX can't handle RGBA) ----
    if img.mode == "RGBA":
        bg = Image.new("RGB", img.size, (255, 255, 255))  # Create a white background
        bg.paste(img, mask=img.getchannel("A"))  # Paste the RGBA image on top of the white background
        img = bg

    # Save the processed image to BytesIO for DOCX insertion
    out = BytesIO()
    img.save(out, format="PNG", optimize=True)
    out.seek(0)

    # Log final image size
    if debug:
        print(f"[debug] Final image size: {img.size}", flush=True)

    return out


def insert_signature(doc, signature_path: str | BytesIO):
    """
    Insert the signature into the DOCX template at the placeholder location.
    """
    def replace_placeholder_with_image(paragraph):
        full_text = ''.join(run.text for run in paragraph.runs)
        if SIGNATURE_PLACEHOLDER not in full_text:
            return False

        before, _, after = full_text.partition(SIGNATURE_PLACEHOLDER)

        # REMOVE ALL EXISTING RUNS
        for run in paragraph.runs:
            run.clear()  # clears the text content but keeps formatting

        # Add new runs
        if before:
            paragraph.add_run(before)

        if signature_path:
            image_run = paragraph.add_run()
            if isinstance(signature_path, BytesIO):  # If it's a BytesIO (processed image)
                image_run.add_picture(signature_path, width=Inches(1.5))  # Fixed width for the signature
            else:  # Fallback to file path if necessary
                image_run.add_picture(signature_path, width=Inches(1.5))

        if after:
            paragraph.add_run(after)

        return True

    # Replace in paragraphs
    for para in doc.paragraphs:
        if SIGNATURE_PLACEHOLDER in para.text:
            if replace_placeholder_with_image(para):
                break

    # Replace in tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    if SIGNATURE_PLACEHOLDER in para.text:
                        if replace_placeholder_with_image(para):
                            return

# ------------------------------------------------------------------

# def insert_signature(doc, signature_path):
#     def replace_placeholder_with_image(paragraph):
#         full_text = ''.join(run.text for run in paragraph.runs)
#         if SIGNATURE_PLACEHOLDER not in full_text:
#             return False

#         before, _, after = full_text.partition(SIGNATURE_PLACEHOLDER)

#         # REMOVE ALL EXISTING RUNS
#         for run in paragraph.runs:
#             run.clear()  # clears the text content but keeps formatting

#         # Add new runs
#         if before:
#             paragraph.add_run(before)

#         if signature_path:
#             image_run = paragraph.add_run()
#             image_run.add_picture(signature_path, width=Inches(1.5))

#         if after:
#             paragraph.add_run(after)

#         return True

#     # Replace in paragraphs
#     for para in doc.paragraphs:
#         if SIGNATURE_PLACEHOLDER in para.text:
#             if replace_placeholder_with_image(para):
#                 break

#     # Replace in tables
#     for table in doc.tables:
#         for row in table.rows:
#             for cell in row.cells:
#                 for para in cell.paragraphs:
#                     if SIGNATURE_PLACEHOLDER in para.text:
#                         if replace_placeholder_with_image(para):
#                             return
# ---------------------------------------------------------------------
def generate_placeholder_map(row):
    return {
        f"<<{col}>>": str(row[col]) if not pd.isna(row[col]) else ""
        for col in row.index
    }


# def generate_notice_for_row(row):
#     full_record_id = str(row["Record Id"])
#     clean_record_id = full_record_id.replace("zcrm_", "")

#     # Locate signature
#     signature_path = None
#     for ext in [".png", ".jpg"]:
#         possible_path = os.path.join(SIGNATURE_FOLDER, f"{clean_record_id}{ext}")
#         if os.path.exists(possible_path):
#             signature_path = possible_path
#             break

#     # Load template
#     doc = Document(TEMPLATE_PATH)
#     placeholder_map = generate_placeholder_map(row)

#     # Replace placeholders
#     for para in doc.paragraphs:
#         replace_text_in_paragraph(para, placeholder_map)
#     for table in doc.tables:
#         replace_text_in_table(table, placeholder_map)

#     # Insert signature
#     insert_signature(doc, signature_path)

#     # Generate dynamic file name
#     first_name = str(row.get("First Name", "")).strip().replace(" ", "_")
#     last_name = str(row.get("Last Name", "")).strip().replace(" ", "_")
#     unique_data = str(row.get("Unique Data", "")).strip().replace(" ", "_")

#     filename_base = f"{first_name}_{last_name}_{unique_data}"

#     output_docx = os.path.join(OUTPUT_FOLDER, f"{filename_base}.docx")
#     output_pdf = os.path.join(OUTPUT_FOLDER, f"{filename_base}.pdf")

#     # Save and convert
#     doc.save(output_docx)
#     convert(output_docx, output_pdf)
#     os.remove(output_docx)

def generate_notice_for_row(row):
    full_record_id = str(row["Record Id"])
    clean_record_id = full_record_id.replace("zcrm_", "")

    # Locate signature
    signature_path = None
    for ext in [".png", ".jpg"]:
        possible_path = os.path.join(SIGNATURE_FOLDER, f"{clean_record_id}{ext}")
        if os.path.exists(possible_path):
            signature_path = possible_path
            break

    # If signature found, preprocess it (crop and resize)
    if signature_path:
        with open(signature_path, 'rb') as sig_file:
            signature_path = preprocess_signature_image(sig_file)  # Apply crop and resize

    # Load template
    doc = Document(TEMPLATE_PATH)
    placeholder_map = generate_placeholder_map(row)

    # Replace placeholders
    for para in doc.paragraphs:
        replace_text_in_paragraph(para, placeholder_map)
    for table in doc.tables:
        replace_text_in_table(table, placeholder_map)

    # Insert signature (processed image if available)
    insert_signature(doc, signature_path)

    # Generate dynamic file name
    first_name = str(row.get("First Name", "")).strip().replace(" ", "_")
    last_name = str(row.get("Last Name", "")).strip().replace(" ", "_")
    unique_data = str(row.get("Unique Data", "")).strip().replace(" ", "_")

    filename_base = f"{first_name}_{last_name}_{unique_data}"

    # Save and convert
    output_docx = os.path.join(OUTPUT_FOLDER, f"{filename_base}.docx")
    output_pdf = os.path.join(OUTPUT_FOLDER, f"{filename_base}.pdf")

    # Save DOCX and convert to PDF
    doc.save(output_docx)
    convert(output_docx, output_pdf)
    os.remove(output_docx)


def generate_all_notices():
    os.makedirs(OUTPUT_FOLDER, exist_ok=True)
    df = pd.read_excel(EXCEL_PATH, sheet_name="CleanedData")
    print(f"🧾 Generating notices for {len(df)} records...")

    for _, row in tqdm(df.iterrows(), total=len(df)):
        generate_notice_for_row(row)

    print(f"\n✅ All {len(df)} notices generated in PDF format at: {OUTPUT_FOLDER}")

if __name__ == "__main__":
    generate_all_notices()



# -------------------------------------------------------------------------------------------