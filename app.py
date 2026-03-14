import streamlit as st
import anthropic
import pdfplumber
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import json
import base64
import io
import os
import re
from datetime import datetime
from pathlib import Path

# ─────────────────────────────────────────────
# PAGE CONFIG
# ─────────────────────────────────────────────
st.set_page_config(
    page_title="Rent Roll Alchemy",
    page_icon="⚗️",
    layout="centered",
    initial_sidebar_state="collapsed",
)

# ─────────────────────────────────────────────
# STYLES
# ─────────────────────────────────────────────
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600&display=swap');

    html, body, [class*="css"] { font-family: 'Inter', sans-serif; }

    .main > div {
        padding-top: 2rem;
        max-width: 820px;
        margin: 0 auto;
    }

    .brand-header {
        text-align: center;
        padding: 2rem 0 1.8rem 0;
        border-bottom: 1px solid #e8e8e8;
        margin-bottom: 2rem;
    }
    .brand-tagline {
        font-size: 0.75rem;
        font-weight: 500;
        letter-spacing: 0.14em;
        text-transform: uppercase;
        color: #aaa;
        margin-bottom: 0.6rem;
    }
    .brand-title {
        font-size: 2.1rem;
        font-weight: 600;
        color: #1a1a1a;
        letter-spacing: -0.03em;
        margin-bottom: 0.5rem;
    }
    .brand-sub {
        font-size: 0.97rem;
        color: #666;
        line-height: 1.6;
        max-width: 520px;
        margin: 0 auto;
    }

    .upload-hint {
        font-size: 0.8rem;
        color: #aaa;
        text-align: center;
        margin-top: 0.35rem;
    }

    .warning-box {
        background: #fffbf0;
        border: 1px solid #f0d060;
        border-radius: 6px;
        padding: 0.85rem 1.1rem;
        margin: 1rem 0;
        font-size: 0.88rem;
        color: #7a5f00;
    }
    .success-box {
        background: #f4faf4;
        border: 1px solid #a8d8a8;
        border-radius: 6px;
        padding: 0.85rem 1.1rem;
        margin: 1rem 0;
        font-size: 0.88rem;
        color: #2a6a2a;
    }

    .preview-label {
        font-size: 0.75rem;
        font-weight: 600;
        letter-spacing: 0.1em;
        text-transform: uppercase;
        color: #999;
        margin-bottom: 0.4rem;
        margin-top: 1.2rem;
    }

    .flag-link {
        font-size: 0.76rem;
        color: #bbb;
        text-align: center;
        margin-top: 0.5rem;
    }
    .flag-link a { color: #bbb; text-decoration: underline; }

    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    header {visibility: hidden;}

    [data-testid="stFileUploader"] {
        border: 2px dashed #ddd;
        border-radius: 8px;
        padding: 0.4rem;
        background: #fafafa;
        transition: border-color 0.2s;
    }
    [data-testid="stFileUploader"]:hover { border-color: #999; }

    [data-testid="stDownloadButton"] > button {
        background-color: #1a1a1a !important;
        color: white !important;
        border: none !important;
        border-radius: 6px !important;
        font-size: 0.92rem !important;
        font-weight: 500 !important;
        padding: 0.65rem 1.4rem !important;
        width: 100% !important;
    }
    [data-testid="stDownloadButton"] > button:hover {
        background-color: #333 !important;
    }
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────
# HEADER
# ─────────────────────────────────────────────
st.markdown("""
<div class="brand-header">
    <div class="brand-tagline">⚗️ &nbsp; Document Intelligence for CRE</div>
    <div class="brand-title">Rent Roll Alchemy</div>
    <div class="brand-sub">Upload a rent roll in any format. Get a clean, analysis-ready Excel file in under 90 seconds.</div>
</div>
""", unsafe_allow_html=True)


# ─────────────────────────────────────────────
# CLAUDE CLIENT
# ─────────────────────────────────────────────
@st.cache_resource
def get_client():
    api_key = os.environ.get("ANTHROPIC_API_KEY", "")
    if not api_key:
        try:
            api_key = st.secrets["ANTHROPIC_API_KEY"]
        except Exception:
            pass
    return anthropic.Anthropic(api_key=api_key)


# ─────────────────────────────────────────────
# STAGE 1 — EXTRACTION HELPERS
# ─────────────────────────────────────────────

def extract_from_digital_pdf(file_bytes: bytes) -> str:
    text_parts = []
    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if text:
                text_parts.append(text)
            tables = page.extract_tables()
            for table in tables:
                for row in table:
                    if row:
                        cleaned = [str(c).strip() if c else "" for c in row]
                        text_parts.append("\t".join(cleaned))
    return "\n".join(text_parts)


def extract_via_claude_vision(client, image_bytes: bytes, media_type: str) -> str:
    b64 = base64.standard_b64encode(image_bytes).decode("utf-8")
    response = client.messages.create(
        model="claude-sonnet-4-20250514",
        max_tokens=4096,
        messages=[{
            "role": "user",
            "content": [
                {
                    "type": "image",
                    "source": {"type": "base64", "media_type": media_type, "data": b64},
                },
                {
                    "type": "text",
                    "text": (
                        "This is a page from a commercial real estate rent roll document. "
                        "Extract ALL text exactly as it appears — every number, date, tenant name, "
                        "unit number, and column header. Preserve the tabular layout using tabs. "
                        "Do not summarize or skip any rows. Output raw extracted text only."
                    ),
                },
            ],
        }],
    )
    return response.content[0].text


def extract_from_scanned_pdf(client, file_bytes: bytes) -> str:
    try:
        from pdf2image import convert_from_bytes
        images = convert_from_bytes(file_bytes, dpi=200)
        pages = []
        for i, img in enumerate(images):
            buf = io.BytesIO()
            img.save(buf, format="PNG")
            page_text = extract_via_claude_vision(client, buf.getvalue(), "image/png")
            pages.append(f"--- Page {i+1} ---\n{page_text}")
        return "\n\n".join(pages)
    except ImportError:
        # pdf2image unavailable — pass PDF bytes directly to Claude Vision
        return extract_via_claude_vision(client, file_bytes, "application/pdf")


def extract_from_excel(file_bytes: bytes, filename: str) -> str:
    try:
        ext = Path(filename).suffix.lower()
        if ext == ".csv":
            df = pd.read_csv(io.BytesIO(file_bytes), dtype=str, keep_default_na=False)
        else:
            df = pd.read_excel(io.BytesIO(file_bytes), dtype=str, keep_default_na=False)
        return df.to_string(index=False)
    except Exception as e:
        return f"Error reading spreadsheet: {e}"


def is_digital_pdf(file_bytes: bytes) -> bool:
    try:
        with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
            chars = 0
            for page in pdf.pages[:3]:
                chars += len((page.extract_text() or "").strip())
            return chars > 120
    except Exception:
        return False


def quality_check(text: str) -> bool:
    words = re.findall(r'\b[a-zA-Z0-9]{2,}\b', text)
    return len(words) >= 50


# ─────────────────────────────────────────────
# STAGE 2 — STRUCTURING PROMPTS
# ─────────────────────────────────────────────

SYSTEM_PROMPT = """You are a commercial real estate data extraction specialist. Your sole job is to parse raw text from rent roll documents and return perfectly structured JSON.

CRITICAL RULES:
1. Return ONLY a valid JSON array. No preamble, no explanation, no markdown fences.
2. Each element in the array represents one tenant/lease row.
3. If a field cannot be determined, use null — never guess or fabricate.
4. Include a "confidence" field per row (0.0–1.0) for your overall confidence in that row.

EXACT OUTPUT SCHEMA — each object must have these keys:
{
  "tenant_name": string or null,
  "unit_suite": string or null,
  "square_footage": number or null,
  "lease_start_date": "YYYY-MM-DD" or null,
  "lease_end_date": "YYYY-MM-DD" or null,
  "monthly_base_rent": number or null,
  "annual_base_rent": number or null,
  "rent_psf_annual": number or null,
  "annual_escalation": string or null,
  "lease_type": string or null,
  "notes": string or null,
  "confidence": number
}

NORMALIZATION RULES:
- Rent: if only one value given, calculate the other (monthly × 12 = annual). If a rent number seems too large to be monthly given the SF (e.g., $48,000/mo for 800 SF unit), treat it as annual.
- Dates: normalize any format to YYYY-MM-DD. Ambiguous 2-digit years → assume 2000s.
- SF: strip commas, store as plain number.
- Vacant suites: tenant_name = "VACANT", all rent fields = 0, note = "Vacant suite".

ANOMALY FLAGS — append to "notes" field (don't replace existing content):
- "DATE_ERROR: lease end precedes lease start" — if end < start
- "RENT_AMBIGUITY: figure may be annual not monthly" — if monthly seems implausibly high for the SF
- "MISSING: [field]" — for any required field (SF, rent, lease dates) that could not be found
- "LOW_CONFIDENCE" — if confidence < 0.80

EXCLUSIONS: Do not include header rows, subtotals, or summary rows. Only actual tenant/lease rows."""

USER_PROMPT_TPL = """Parse every tenant row from the following rent roll text and return the JSON array.

RAW TEXT:
{text}

Return ONLY the JSON array. Nothing else."""


def structure_data(client, extracted_text: str) -> list:
    response = client.messages.create(
        model="claude-sonnet-4-20250514",
        max_tokens=8000,
        system=SYSTEM_PROMPT,
        messages=[{
            "role": "user",
            "content": USER_PROMPT_TPL.format(text=extracted_text[:12000]),
        }],
    )
    raw = response.content[0].text.strip()
    # Strip accidental markdown fences
    raw = re.sub(r'^```[a-zA-Z]*\n?', '', raw)
    raw = re.sub(r'\n?```$', '', raw.strip())
    return json.loads(raw)


# ─────────────────────────────────────────────
# EXCEL BUILDER
# ─────────────────────────────────────────────

COLUMNS = [
    ("Tenant Name",        "tenant_name"),
    ("Unit / Suite #",     "unit_suite"),
    ("SF",                 "square_footage"),
    ("Lease Start",        "lease_start_date"),
    ("Lease End",          "lease_end_date"),
    ("Monthly Rent ($)",   "monthly_base_rent"),
    ("Annual Rent ($)",    "annual_base_rent"),
    ("Rent PSF (Annual)",  "rent_psf_annual"),
    ("Escalation",         "annual_escalation"),
    ("Lease Type",         "lease_type"),
    ("Notes / Flags",      "notes"),
]

YELLOW_FILL   = PatternFill(start_color="FFF9C4", end_color="FFF9C4", fill_type="solid")
HEADER_FILL   = PatternFill(start_color="1C1C1C", end_color="1C1C1C", fill_type="solid")
SUMMARY_FILL  = PatternFill(start_color="EFEFEF", end_color="EFEFEF", fill_type="solid")
VACANT_FILL   = PatternFill(start_color="FFF3E0", end_color="FFF3E0", fill_type="solid")
HEADER_FONT   = Font(name="Calibri", bold=True, color="FFFFFF", size=10)
SUMMARY_FONT  = Font(name="Calibri", bold=True, size=10)
BODY_FONT     = Font(name="Calibri", size=10)
ROW_BORDER    = Border(bottom=Side(style="thin", color="E8E8E8"))


# ─────────────────────────────────────────────
# ROLLOVER SCHEDULE HELPERS
# ─────────────────────────────────────────────

def parse_year(date_str) -> int | None:
    """Extract the expiry year from a date string."""
    if not date_str:
        return None
    s = str(date_str).strip()
    # YYYY-MM-DD
    import re as _re
    m = _re.search(r"(\d{4})", s)
    if m:
        y = int(m.group(1))
        if 2000 <= y <= 2060:
            return y
    return None


def compute_rollover(rows: list) -> dict:
    """
    Returns {year: {"annual_rent": float, "sf": float, "tenants": [str]}}
    Only non-vacant rows with a parseable lease_end_date are included.
    """
    schedule: dict = {}
    for row in rows:
        if str(row.get("tenant_name") or "").upper() == "VACANT":
            continue
        yr = parse_year(row.get("lease_end_date"))
        if yr is None:
            continue
        rent = float(row.get("annual_base_rent") or 0)
        sf   = float(row.get("square_footage") or 0)
        name = str(row.get("tenant_name") or "Unknown")
        if yr not in schedule:
            schedule[yr] = {"annual_rent": 0.0, "sf": 0.0, "tenants": []}
        schedule[yr]["annual_rent"] += rent
        schedule[yr]["sf"]          += sf
        schedule[yr]["tenants"].append(name)
    return schedule


def build_rollover_sheet(wb, rows: list):
    """Add a 'Rollover Schedule' sheet to the workbook."""
    schedule = compute_rollover(rows)
    if not schedule:
        return

    ws = wb.create_sheet("Rollover Schedule")

    # ── Title ──
    ws.merge_cells("A1:E1")
    title_cell = ws["A1"]
    title_cell.value = "Lease Expiry Rollover Schedule"
    title_cell.font  = Font(name="Calibri", bold=True, size=13, color="1A1A1A")
    title_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:E2")
    sub = ws["A2"]
    sub.value = "Annual rent and square footage expiring by year (excludes vacant suites)"
    sub.font  = Font(name="Calibri", size=9, color="888888", italic=True)
    ws.row_dimensions[2].height = 16

    # ── Headers ──
    headers = ["Expiry Year", "Annual Rent Expiring ($)", "SF Expiring", "# Tenants", "Tenants"]
    h_fill  = PatternFill(start_color="1A1A1A", end_color="1A1A1A", fill_type="solid")
    h_font  = Font(name="Calibri", bold=True, size=10, color="FFFFFF")
    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=4, column=ci, value=h)
        c.fill = h_fill
        c.font = h_font
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[4].height = 24

    # ── Data rows ──
    sorted_years = sorted(schedule.keys())
    total_rent   = sum(v["annual_rent"] for v in schedule.values())

    # Colour gradient: darker = more rent expiring
    row_fills = ["F8F6F2", "EEF2F5", "E8F0E8", "FFF8E8", "FCEEE8"]

    for ri, yr in enumerate(sorted_years, 5):
        data   = schedule[yr]
        rent   = data["annual_rent"]
        sf     = data["sf"]
        names  = ", ".join(data["tenants"])
        n      = len(data["tenants"])
        pct    = (rent / total_rent * 100) if total_rent > 0 else 0
        fill_c = row_fills[ri % len(row_fills)]
        rfill  = PatternFill(start_color=fill_c, end_color=fill_c, fill_type="solid")
        rfont  = Font(name="Calibri", size=10)

        values = [yr, rent, sf, n, names]
        for ci, val in enumerate(values, 1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.fill = rfill
            c.font = rfont
            c.alignment = Alignment(vertical="center", wrap_text=(ci == 5))
            c.border = Border(bottom=Side(style="thin", color="E8E8E8"))
            if ci == 1:
                c.font = Font(name="Calibri", size=10, bold=True)
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif ci == 2:
                c.number_format = "$#,##0"
                # Add % annotation in the notes
                pct_cell = ws.cell(row=ri, column=6,
                                   value=f"{pct:.1f}% of total rent")
                pct_cell.font = Font(name="Calibri", size=9, color="888888", italic=True)
                pct_cell.alignment = Alignment(vertical="center")
            elif ci == 3:
                c.number_format = "#,##0"

        ws.row_dimensions[ri].height = max(18, 14 * ((len(names) // 60) + 1))

    # ── Totals row ──
    tr = len(sorted_years) + 5
    tot_fill = PatternFill(start_color="EEF2F5", end_color="EEF2F5", fill_type="solid")
    tot_font = Font(name="Calibri", bold=True, size=10)
    tot_vals = ["TOTAL", total_rent,
                sum(v["sf"] for v in schedule.values()),
                sum(len(v["tenants"]) for v in schedule.values()), ""]
    for ci, val in enumerate(tot_vals, 1):
        c = ws.cell(row=tr, column=ci, value=val)
        c.fill = tot_fill
        c.font = tot_font
        c.alignment = Alignment(horizontal="center" if ci == 1 else "left", vertical="center")
        if ci == 2:
            c.number_format = "$#,##0"
        elif ci == 3:
            c.number_format = "#,##0"

    # ── Column widths ──
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 12
    ws.column_dimensions["E"].width = 50
    ws.column_dimensions["F"].width = 22

    ws.freeze_panes = "A5"


def build_excel(rows: list, original_filename: str) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Rent Roll"

    # Header
    for ci, (header, _) in enumerate(COLUMNS, 1):
        c = ws.cell(row=1, column=ci, value=header)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 26

    total_sf = total_monthly = total_annual = 0
    tenant_count = vacant_count = 0

    for ri, row in enumerate(rows, 2):
        is_vacant = str(row.get("tenant_name") or "").upper() == "VACANT"
        conf = float(row.get("confidence") or 1.0)
        low_conf = conf < 0.80

        tenant_count += 0 if is_vacant else 1
        vacant_count += 1 if is_vacant else 0

        for ci, (_, key) in enumerate(COLUMNS, 1):
            val = row.get(key)

            # Auto-calculate rent PSF if missing
            if key == "rent_psf_annual" and val is None:
                try:
                    sf = float(row.get("square_footage") or 0)
                    ann = float(row.get("annual_base_rent") or 0)
                    if sf > 0 and ann > 0:
                        val = round(ann / sf, 2)
                except (TypeError, ValueError):
                    pass

            c = ws.cell(row=ri, column=ci, value=val)
            c.font = BODY_FONT
            c.border = ROW_BORDER
            c.alignment = Alignment(vertical="center", wrap_text=(key == "notes"))

            if low_conf:
                c.fill = YELLOW_FILL
            elif is_vacant:
                c.fill = VACANT_FILL

            if key in ("monthly_base_rent", "annual_base_rent") and val is not None:
                c.number_format = "#,##0.00"
            elif key == "rent_psf_annual" and val is not None:
                c.number_format = "#,##0.00"
            elif key == "square_footage" and val is not None:
                c.number_format = "#,##0"

        try:
            total_sf += float(row.get("square_footage") or 0)
        except (TypeError, ValueError):
            pass
        try:
            total_monthly += float(row.get("monthly_base_rent") or 0)
        except (TypeError, ValueError):
            pass
        try:
            total_annual += float(row.get("annual_base_rent") or 0)
        except (TypeError, ValueError):
            pass

    # Summary row
    sr = len(rows) + 2
    summary = {
        "tenant_name": f"TOTAL  ·  {tenant_count} tenants  ·  {vacant_count} vacant",
        "square_footage": total_sf or None,
        "monthly_base_rent": total_monthly or None,
        "annual_base_rent": total_annual or None,
        "notes": "Summary row — auto-generated",
    }
    for ci, (_, key) in enumerate(COLUMNS, 1):
        val = summary.get(key)
        c = ws.cell(row=sr, column=ci, value=val)
        c.fill = SUMMARY_FILL
        c.font = SUMMARY_FONT
        c.alignment = Alignment(vertical="center")
        if key in ("monthly_base_rent", "annual_base_rent") and val is not None:
            c.number_format = "#,##0.00"
        elif key == "square_footage" and val is not None:
            c.number_format = "#,##0"

    # Column widths
    widths = [28, 13, 11, 13, 13, 17, 17, 16, 13, 13, 42]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}{len(rows) + 1}"

    # ── Rollover Schedule tab ──
    build_rollover_sheet(wb, rows)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ─────────────────────────────────────────────
# PREVIEW HELPER
# ─────────────────────────────────────────────

def to_preview_df(rows: list) -> pd.DataFrame:
    out = []
    for r in rows[:10]:
        out.append({
            "Tenant":       r.get("tenant_name") or "",
            "Unit":         r.get("unit_suite") or "",
            "SF":           r.get("square_footage"),
            "Lease End":    r.get("lease_end_date") or "",
            "Monthly ($)":  r.get("monthly_base_rent"),
            "Annual ($)":   r.get("annual_base_rent"),
            "Conf.":        r.get("confidence"),
            "Notes":        (r.get("notes") or "")[:55],
        })
    return pd.DataFrame(out)


# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────

uploaded = st.file_uploader(
    "Drop your rent roll here",
    type=["pdf", "png", "jpg", "jpeg", "xlsx", "xls", "csv"],
    help="PDF (digital or scanned), images, or Excel files — up to 15 MB",
)
st.markdown(
    '<p class="upload-hint">Accepts PDFs (digital or scanned), images, and Excel files.</p>',
    unsafe_allow_html=True,
)

if uploaded is not None:
    file_bytes = uploaded.read()
    filename   = uploaded.name
    ext        = Path(filename).suffix.lower()

    if len(file_bytes) > 15 * 1024 * 1024:
        st.error("File exceeds the 15 MB limit. Please upload a smaller file.")
        st.stop()

    st.markdown("<br>", unsafe_allow_html=True)
    client = get_client()
    extracted = ""

    # ── Stage 1 ──
    with st.status("Extracting text...", expanded=False) as s1:
        try:
            if ext == ".pdf":
                if is_digital_pdf(file_bytes):
                    st.write("Digital PDF detected — text extraction mode.")
                    extracted = extract_from_digital_pdf(file_bytes)
                    if not quality_check(extracted):
                        st.write("Text too sparse — switching to vision.")
                        extracted = extract_from_scanned_pdf(client, file_bytes)
                else:
                    st.write("Scanned PDF detected — vision extraction mode.")
                    extracted = extract_from_scanned_pdf(client, file_bytes)
            elif ext in (".png", ".jpg", ".jpeg"):
                st.write("Image detected — vision extraction mode.")
                mtype = {"png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg"}[ext.lstrip(".")]
                extracted = extract_via_claude_vision(client, file_bytes, mtype)
            else:
                st.write("Spreadsheet detected — reading directly.")
                extracted = extract_from_excel(file_bytes, filename)
            s1.update(label="Extraction complete.", state="complete")
        except Exception as e:
            st.error(f"Extraction error: {e}")
            st.stop()

    if not quality_check(extracted):
        st.markdown("""
        <div class="warning-box">
            ⚠️ <strong>Low document quality detected.</strong>
            The extracted text appears sparse or unclear — results may be incomplete.
            A higher-resolution scan will improve accuracy.
        </div>""", unsafe_allow_html=True)

    # ── Stage 2 ──
    rows = []
    with st.status("Structuring data...", expanded=False) as s2:
        try:
            rows = structure_data(client, extracted)
            s2.update(label=f"Structured {len(rows)} rows.", state="complete")
        except json.JSONDecodeError as e:
            st.error(f"Parsing error — Claude returned malformed JSON. Try re-uploading. ({e})")
            st.stop()
        except Exception as e:
            st.error(f"Structuring error: {e}")
            st.stop()

    if not rows:
        st.warning("No tenant rows were found. Make sure this is a rent roll document.")
        st.stop()

    # ── Stage 3 ──
    with st.status("Building Excel file...", expanded=False) as s3:
        try:
            excel_bytes = build_excel(rows, filename)
            s3.update(label="Excel file ready.", state="complete")
        except Exception as e:
            st.error(f"Excel build error: {e}")
            st.stop()

    # ── Result summary ──
    low_conf = sum(1 for r in rows if float(r.get("confidence") or 1.0) < 0.80)
    flagged  = sum(1 for r in rows if r.get("notes"))
    parts = [f"<strong>{len(rows)} rows extracted.</strong>"]
    if low_conf:
        parts.append(f"⚠️ {low_conf} low-confidence rows highlighted yellow in Excel.")
    if flagged:
        parts.append(f"🚩 {flagged} rows include notes or anomaly flags.")

    st.markdown(f'<div class="success-box">✓ {"&nbsp; &nbsp;".join(parts)}</div>', unsafe_allow_html=True)

    # ── Stat cards ──
    non_vacant = [r for r in rows if str(r.get("tenant_name") or "").upper() != "VACANT"]
    vacant     = [r for r in rows if str(r.get("tenant_name") or "").upper() == "VACANT"]
    total_sf_disp   = sum(float(r.get("square_footage") or 0) for r in rows)
    total_ann_disp  = sum(float(r.get("annual_base_rent") or 0) for r in non_vacant)

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.markdown(f"""
        <div style="background:#fff;border:1px solid #E8E6E0;border-radius:8px;padding:1rem;text-align:center;">
          <div style="font-size:1.6rem;font-weight:700;color:#1A1A1A;">{len(non_vacant)}</div>
          <div style="font-size:0.7rem;color:#999;text-transform:uppercase;letter-spacing:0.07em;margin-top:0.2rem;">Tenants</div>
        </div>""", unsafe_allow_html=True)
    with c2:
        st.markdown(f"""
        <div style="background:#fff;border:1px solid #E8E6E0;border-radius:8px;padding:1rem;text-align:center;">
          <div style="font-size:1.6rem;font-weight:700;color:#1A1A1A;">{len(vacant)}</div>
          <div style="font-size:0.7rem;color:#999;text-transform:uppercase;letter-spacing:0.07em;margin-top:0.2rem;">Vacant</div>
        </div>""", unsafe_allow_html=True)
    with c3:
        sf_display = f"{total_sf_disp:,.0f}" if total_sf_disp else "—"
        st.markdown(f"""
        <div style="background:#fff;border:1px solid #E8E6E0;border-radius:8px;padding:1rem;text-align:center;">
          <div style="font-size:1.6rem;font-weight:700;color:#1A1A1A;">{sf_display}</div>
          <div style="font-size:0.7rem;color:#999;text-transform:uppercase;letter-spacing:0.07em;margin-top:0.2rem;">Total SF</div>
        </div>""", unsafe_allow_html=True)
    with c4:
        ann_display = f"${total_ann_disp:,.0f}" if total_ann_disp else "—"
        st.markdown(f"""
        <div style="background:#fff;border:1px solid #E8E6E0;border-radius:8px;padding:1rem;text-align:center;">
          <div style="font-size:1.3rem;font-weight:700;color:#1A1A1A;">{ann_display}</div>
          <div style="font-size:0.7rem;color:#999;text-transform:uppercase;letter-spacing:0.07em;margin-top:0.2rem;">Annual Rent</div>
        </div>""", unsafe_allow_html=True)

    st.markdown("<div style='margin-top:1.2rem;'></div>", unsafe_allow_html=True)

    # ── Preview ──
    st.markdown('<p class="preview-label">Preview — first 10 rows</p>', unsafe_allow_html=True)
    st.dataframe(to_preview_df(rows), use_container_width=True, hide_index=True)
    if len(rows) > 10:
        st.caption(f"Showing 10 of {len(rows)} rows. All rows included in the download.")

    # ── Rollover Schedule visual ──
    schedule = compute_rollover(rows)
    if schedule:
        st.markdown('<p class="preview-label">Lease Expiry Rollover</p>', unsafe_allow_html=True)
        st.markdown(
            "<p style='font-size:0.8rem;color:#888;margin-top:-0.4rem;margin-bottom:0.8rem;'>"
            "Annual rent expiring by year — excludes vacant suites</p>",
            unsafe_allow_html=True,
        )

        sorted_years = sorted(schedule.keys())
        total_rent   = sum(v["annual_rent"] for v in schedule.values())

        for yr in sorted_years:
            data  = schedule[yr]
            rent  = data["annual_rent"]
            sf    = data["sf"]
            n     = len(data["tenants"])
            pct   = (rent / total_rent) if total_rent > 0 else 0
            names = ", ".join(data["tenants"][:3])
            if len(data["tenants"]) > 3:
                names += f" +{len(data['tenants']) - 3} more"

            bar_color = "#1A1A1A" if pct > 0.25 else ("#555" if pct > 0.10 else "#AAAAAA")

            st.markdown(f"""
            <div style="margin-bottom:0.6rem;">
              <div style="display:flex;align-items:center;gap:0.8rem;margin-bottom:0.25rem;">
                <span style="font-size:0.85rem;font-weight:600;color:#1A1A1A;width:38px;">{yr}</span>
                <div style="flex:1;background:#F0EFEB;border-radius:3px;height:18px;overflow:hidden;">
                  <div style="width:{max(pct*100, 1):.1f}%;background:{bar_color};height:100%;border-radius:3px;"></div>
                </div>
                <span style="font-size:0.82rem;color:#444;white-space:nowrap;min-width:90px;text-align:right;">
                  ${rent:,.0f} &nbsp;<span style="color:#999;">({pct*100:.0f}%)</span>
                </span>
              </div>
              <div style="margin-left:46px;font-size:0.74rem;color:#888;">{n} tenant{"s" if n != 1 else ""} · {sf:,.0f} SF · {names}</div>
            </div>
            """, unsafe_allow_html=True)

        st.markdown(
            f"<p style='font-size:0.75rem;color:#aaa;margin-top:0.5rem;'>"
            f"Full rollover table included in the Excel download as a second tab.</p>",
            unsafe_allow_html=True,
        )

    st.markdown("<br>", unsafe_allow_html=True)

    # ── Download ──
    date_str     = datetime.today().strftime("%Y-%m-%d")
    output_name  = f"{Path(filename).stem}_processed_{date_str}.xlsx"

    st.download_button(
        label="⬇  Download Clean Excel",
        data=excel_bytes,
        file_name=output_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

    st.markdown(
        '<div class="flag-link">Something off? '
        '<a href="mailto:feedback@rentrollalchemy.com">Flag an error</a></div>',
        unsafe_allow_html=True,
    )
