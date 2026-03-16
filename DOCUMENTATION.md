# Reports & Notices Generation System

## What This Project Does

This system automates the lead data workflow at Levi & Korsinsky LLP. It pulls client/lead data from our Zoho CRM, cleans it up (fixes formatting issues, validates fields, flags bad records), identifies duplicate entries, and generates personalized legal notice PDFs from Word templates -- complete with electronic signature insertion.

Before this system existed, most of this was done manually or with scattered scripts. Now the whole pipeline runs through a single web interface.

### The four main things it does:

1. **Report generation** -- Pulls lead data from Zoho CRM, cleans/validates every field, and outputs a structured Excel workbook split into "clean" and "flagged" sheets.

2. **Lead deduplication** -- Takes a CSV or Excel file and flags duplicate records using a priority-based matching system (same email, same phone, same name + address, etc.).

3. **Local file cleaning** -- Same cleaning pipeline as #1, but works on uploaded Excel/CSV files instead of pulling from the CRM. Useful for cleaning data that didn't come from Zoho.

4. **Notice generation** -- Fills a Word template with each lead's details, inserts their signature image (pulled from Zoho attachments), converts to PDF, and packages everything into a downloadable ZIP.

### Tech stack

- **Frontend**: Streamlit (the web UI everyone interacts with)
- **Backend API**: FastAPI + Uvicorn (REST endpoints, mostly for programmatic access)
- **Data processing**: pandas, openpyxl
- **Documents**: python-docx for Word files, docx2pdf / LibreOffice for PDF conversion
- **CRM**: Zoho CRM REST API with OAuth 2.0
- **Deployment**: Docker container with Nginx reverse proxy, managed by Supervisor

---

## Project Structure

```
ai-reports-and-notices/
|-- Dockerfile
|-- nginx.conf
|-- requirements.txt
|-- data/
|   +-- uszips.xlsx              # US ZIP code lookup table (ZIP -> City, State)
+-- src/notice_generation/
    |-- config.py                # Loads secrets from env file, handles credentials
    |-- api_service/
    |   |-- main.py              # FastAPI endpoints
    |   |-- helper.py            # All Zoho CRM communication (OAuth, data fetch, signatures)
    |   |-- cleaner_logic.py     # The data cleaning/validation pipeline
    |   |-- notice_logic.py      # Notice PDF generation from Word templates
    |   |-- utils_pdf.py         # Word-to-PDF conversion (tries docx2pdf, falls back to LibreOffice)
    |   +-- generate_password.py # Small CLI utility to hash passwords for the credentials file
    +-- ui/
        +-- app.py               # The Streamlit web app (this is what users see)
```

---

## How the Web Interface Works

File: `src/notice_generation/ui/app.py`

### Login

Users need to log in before they can do anything. Credentials are stored as SHA256 hashes -- either loaded from the `secrets.local.env` file or from hardcoded defaults. Nothing fancy here, just basic username/password auth through a Streamlit form.

### The shared input controls

At the top of the page (above the tabs), users pick:

- **Campaign Name** -- dropdown populated from Zoho at startup
- **Lead Status** -- multi-select with 22 options (Plaintiff, Sub. - Signed Retainer, N/A, Duplicate, etc.)
- **Notice Status** -- three radio buttons: All Clients, Notice Sent Clients, Notice Not Sent Clients
- Under the "Advanced" expander: exclude tag, template upload/path

These filters apply to both the Reports and Notices tabs.

### Tab 1: Reports

This is the main workhorse. User clicks "Generate Reports" and the system:

1. Hits the Zoho CRM API and pulls all matching leads
2. Normalizes column names so they match what the cleaner expects
3. Runs every field through validation (names, phone, email, street, ZIP)
4. Uses `uszips.xlsx` to look up City and State from the ZIP code
5. Builds a `Full Address` field by concatenating Street + City + State + ZIP
6. Splits rows into clean vs. flagged (flagged rows get a "Validation Errors" column explaining what's wrong)
7. Packages it all into a ZIP with two Excel files: raw data and cleaned data

The cleaned Excel has two sheets -- CleanedData and FlaggedData.

### Tab 2: Deduplication

User uploads a CSV or Excel file, and the system scans for duplicates using a waterfall approach. Once a record gets tagged at a higher priority, it's excluded from lower checks:

- **P0 -- Same Email**: Strongest match. Probably the same lead entered from two different sources (e.g. Zoho + Wordpress).
- **P1 -- Same Phone**: Same person, family member, or shared phone.
- **P2 -- Same Name + Same Full Address**: Same person, just different contact info on file.
- **P3 -- Same Name + Same Partial Address** (City/State/ZIP match but street differs): Likely same person who moved or has a typo in the street.
- **P4 -- Same Name only**: Weak match -- could be coincidence. Needs manual review.
- **P5 -- Same Full Address only**: Different names at the same address. Could be a household. Needs review.

The output Excel gets three new columns: `Duplicate Priority`, `Duplicate Reason`, and `Action Needs To be Perform`.

### Tab 3: Upload & Clean

This is basically the Reports tab but without the Zoho dependency. Upload any Excel or CSV, and it runs through the same cleaning pipeline. Useful when you get lead data from an external source and just want it cleaned up.

### Tab 4: Notices

Two ways to get the data in:
- **Fetch from CRM** -- same as Reports (uses campaign/status/notice filters)
- **Upload Excel/CSV** -- bring your own data

Either way, the system also needs a Word template (uploaded or specified by path). For each clean lead, it:
1. Grabs the lead's signature image from their Zoho attachments
2. Fills in all the `<<placeholder>>` fields in the template (e.g., `<<First Name>>`, `<<Full Address>>`)
3. Inserts the signature at the `<<CLAIMANT_SIGNATURE>>` placeholder
4. Converts the Word doc to PDF

The final ZIP contains all the generated PDFs, the cleaned workbook, and a separate Excel listing any leads that got skipped because their signature was missing.

---

## The Data Cleaning Pipeline

File: `src/notice_generation/api_service/cleaner_logic.py`

### Column normalization

The `auto_rename_columns()` function handles the fact that Zoho column names don't always match what the cleaner expects. It normalizes both sides (lowercase, strip special characters) and maps them. So `First_Name` from Zoho becomes `First Name` internally.

Expected columns after normalization: First Name, Last Name, Phone, Email, Street, City, State Data, Zip Code.

### What gets validated

Each field has its own cleaning function that returns `(cleaned_value, error_message)`. If the error message is non-empty, that row gets flagged.

**First Name / Last Name**: Title-cased. Only letters, spaces, apostrophes, and hyphens allowed. Must be at least 2 characters. Also checks that first name doesn't equal last name (you'd be surprised how often that happens in the data).

**Phone**: Extracts digits, handles the leading "1" for US numbers, validates that it's a proper 10-digit number using the `phonenumbers` library, and formats it as (XXX) XXX-XXXX.

**Email**: Basic regex check. Rows with @zlk.com emails get dropped entirely (those are internal test entries).

**Street**: Title-cased. Flagged if it's only numbers or contains email/URL patterns.

**ZIP Code**: Extracts the first 5 digits, zero-pads if needed. Then looked up against `uszips.xlsx` to get the City and State.

### What the output looks like

The cleaned output has these columns in order:

```
First Name, Last Name, Email, Phone, Lead_Status, Review_Status,
Unique_Data, Street, City (from ZIP Code), State-ID (from ZIP Code), Full Address
```

`Full Address` is built by concatenating: `Street, City, State ZIP` (e.g., "708 E Front St, Lansford, PA 18232").

Several intermediate/redundant columns get dropped from the final output: `City (from ZIP)`, `State-ID (from ZIP)`, `State (from ZIP Code)`, `ZIP Code`, `Zip Code`, `State Data_id`, `State Data`.

### Where rows end up

- Valid rows go to the **CleanedData** sheet
- Rows with any validation error go to the **FlaggedData** sheet (with a `Validation Errors` column listing everything that was wrong)
- Rows with @zlk.com emails are silently dropped

There's also a sanitization step right before writing to Excel that strips out illegal XML control characters -- without this, openpyxl throws errors on some Zoho data.

---

## Zoho CRM Integration

File: `src/notice_generation/api_service/helper.py`

This is where all the Zoho communication happens.

### Authentication

We use OAuth 2.0 with a refresh token. The access token gets cached in memory and refreshed when it's about to expire (with a 60-second safety margin). Token refresh is thread-safe.

If the primary Zoho datacenter doesn't respond, the code automatically tries others in order: US, India, EU, Australia, China. This handles the occasional regional outages.

Required env vars: `REFRESH_TOKEN`, `CLIENT_ID`, `CLIENT_SECRET`. Optionally `ZOHO_ACCOUNTS_BASE` to pin a specific datacenter.

### Data fetching

Uses Zoho's COQL (their SQL-like query language) to pull leads. The query filters on Campaign, Tag, Lead Status, and Notice Sent status. When the user picks "All Clients", the Notice Sent filter is simply omitted from the query.

Results are paginated in batches of 200. The system keeps fetching until there's no more data or it hits the 100,000 record safety cap.

Each API call has retry logic -- 3 attempts with exponential backoff (1s, 2s, 4s).

### Signature retrieval

For notice generation, each lead needs a signature image. The system looks for it in Zoho's attachments:

1. First, it searches for files named like `{lead_id}_signature.png` (or jpg, etc.)
2. If that doesn't work, it looks for retainer agreement PDFs and tries to extract embedded images using PyMuPDF
3. Found signatures get preprocessed: cropped to remove whitespace, resized to 1.8 inches wide, and if the signature appears on a dark background, the colors get inverted

---

## Notice PDF Generation

File: `src/notice_generation/api_service/notice_logic.py`

### How templates work

Word templates use `<<ColumnName>>` as placeholders. The system builds a mapping from each lead's data and does a find-and-replace across all paragraphs and tables in the document. Both underscore and space variants are supported (`<<Unique_Data>>` and `<<Unique Data>>` both work).

The special placeholder `<<CLAIMANT_SIGNATURE>>` gets replaced with the actual signature image.

### PDF conversion

The Word doc gets saved, then converted to PDF. The system tries `docx2pdf` first (needs Microsoft Word installed), and falls back to LibreOffice's headless mode. Conversions are serialized with a thread lock because both Word and LibreOffice can crash if you hit them with concurrent requests. If neither conversion method is available, the DOCX file is included as-is.

---

## Configuration & Secrets

File: `src/notice_generation/config.py`

The `secrets.local.env` file uses a hybrid format -- standard KEY=VALUE lines for environment variables, plus an INI-style `[credentials]` section for login passwords:

```
REFRESH_TOKEN=1000.abc123...
CLIENT_ID=1000.XYZ...
CLIENT_SECRET=abcdef123456

[credentials]
admin=my_password_here
lakshmi=another_password
```

Passwords under `[credentials]` are SHA256-hashed automatically at load time. You put plain text in the file; the code hashes it before using it.

**Important**: Docker `-e` flags always override file values. So in production you can inject secrets through Docker without touching the file.

---

## REST API Endpoints

File: `src/notice_generation/api_service/main.py`

These are mostly for programmatic access -- the web UI doesn't go through them.

- `GET /` -- Health check. Returns `{"message": "Zoho CRM Cleaner API is running"}`
- `GET /lead-status-options` -- Returns the list of available lead statuses
- `POST /generate-reports/` -- Takes campaign name, statuses, tag exclude, notice sent. Returns a ZIP.
- `POST /generate-notices/` -- Same inputs plus a Word template. Returns a ZIP with PDFs.

---

## Deployment

### Docker

The Dockerfile installs everything: Python 3.12, gcc/g++ (for building native extensions), tesseract OCR, LibreOffice (for PDF conversion), Nginx, and Supervisor.

```bash
# Build the image
docker build -t notice-gen:latest .

# Run it
docker run -d \
  -e CLIENT_ID=<your_client_id> \
  -e CLIENT_SECRET=<your_client_secret> \
  -e REFRESH_TOKEN=<your_refresh_token> \
  -p 80:80 \
  notice-gen:latest
```

Supervisor manages two processes inside the container:
- **Nginx** on port 80 (reverse proxies to Streamlit, handles WebSocket upgrades, 50MB upload limit)
- **Streamlit** on port 8501 (the actual app)

### Local development

```bash
source zvenv/bin/activate
streamlit run src/notice_generation/ui/app.py

# If you need the REST API too:
uvicorn src.notice_generation.api_service.main:app --reload
```

---

## How Errors Are Handled

**Zoho API timeouts**: Each request retries up to 3 times with increasing delays (1s, 2s, 4s). If a datacenter is down, it tries the next one.

**Bad data in leads**: Rows with validation errors don't break the pipeline. They get moved to the FlaggedData sheet with a description of what's wrong. Processing continues for all other rows.

**Missing signatures**: Leads without a valid signature don't get a notice PDF. Instead they're logged to a `missing_signatures_{campaign}.xlsx` file so someone can follow up.

**PDF conversion failures**: If docx2pdf fails (maybe Word isn't installed), it tries LibreOffice. If that also fails, the raw DOCX is included instead of a PDF.

**Illegal characters in CRM data**: Some Zoho records contain control characters that break Excel's XML format. These get stripped out before writing.

**Concurrent access**: OAuth token refresh and PDF conversion are both protected with thread locks to prevent race conditions.

---

## Dependencies

The main packages (full list in `requirements.txt`):

- **fastapi** / **uvicorn** / **streamlit** -- Web frameworks
- **pandas** / **openpyxl** -- Data processing and Excel I/O
- **python-docx** -- Reading and modifying Word templates
- **docx2pdf** -- Word-to-PDF conversion (needs MS Word on the host)
- **pymupdf** -- Extracting images from PDF attachments
- **Pillow** -- Image processing (cropping, resizing, inverting signatures)
- **phonenumbers** -- US phone number validation and formatting
- **email-validator** -- Email format validation
- **requests** -- HTTP client for the Zoho API
- **pytesseract** -- OCR (used for reading text from signature images in some edge cases)
