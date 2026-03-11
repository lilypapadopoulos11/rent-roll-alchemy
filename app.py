import streamlit as st
import pdfplumber
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import anthropic
import base64
import json
import io
import os
import re
from datetime import datetime
from pathlib import Path

# ── Page config ──────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Rent Roll Alchemy",
    page_icon="⚗️",
    layout="centered",
    initial_sidebar_state="collapsed",
)

# ── Styling ───────────────────────────────────────────────────────────────────
st.markdown("""
<style>
  /* Base */
  html, body, [class*="css"] { font-family: 'Inter', 'Helvetica Neue', sans-serif; }

  /* Hide Streamlit chrome */
  #MainMenu, footer, header { visibility: hidden; }

  /* Page background */
  .stApp { background-color: #F8F7F4; }

  /* Main container */
  .block-container { max-width: 760px; padding-top: 3rem; padding-bottom: 4rem; }

  /* Header */
  .rra-header { text-align: center; margin-bottom: 2.5rem; }
  .rra-title {
    font-size: 2.4rem;
    font-weight: 700;
    color: #1A1A1A;
    letter-spacing: -0.03em;
    margin-bottom: 0.4rem;
  }
  .rra-tagline {
    font-size: 1.05rem;
    color: #6B6B6B;
    font-weight: 400;
    margin-bottom: 0.5rem;
  }

  /* Upload zone */
  [data-testid="stFileUploader"] {
    background: #FFFFFF;
    border: 2px dashed #CFCDC7;
    border-radius: 10px;
    padding: 1.2rem;
    transition: border-color 0.2s;
  }
  [data-testid="stFileUploader"]:hover { border-color: #1A1A1A; }

  /* Upload hint */
  .upload-hint {
    text-align: center;
    font-size: 0.82rem;
    color: #9B9B9B;
    margin-top: 0.5rem;
    margin-bottom: 1.5rem;
  }

  /* Status messages */
  .status-box {
    background: #FFFFFF;
    border: 1px solid #E8E6E0;
    border-left: 4px solid #1A1A1A;
    border-radius: 6px;
    padding: 0.9rem 1.2rem;
    margin: 1rem 0;
    font-size: 0.92rem;
    color: #1A1A1A;
  }
  .status-warning {
    border-left-color: #D4A017;
    background: #FFFBF0;
  }
  .status-error {
    border-left-color: #C0392B;
    background: #FDF5F5;
  }

  /* Preview table */
  .preview-label {
    font-size: 0.78rem;
    font-weight: 600;
    text-transform: uppercase;
    letter-spacing: 0.08em;
    color: #9B9B9B;
    margin-top: 1.8rem;
    margin-bottom: 0.6rem;
  }

  /* Download + feedback row */
  .bottom-row {
    margin-top: 1.2rem;
    display: flex;
    align-items: center;
    justify-content: space-between;
  }
  .feedback-link {
    font-size: 0.8rem;
    color: #9B9B9B;
    text-decoration: none;
  }
  .feedback-link:hover { color: #1A1A1A; }

  /* Summary card */
  .summary-grid {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 0.8rem;
    margin: 1.5rem 0;
  }
  .summary-card {
    background: #FFFFFF;
    border: 1px solid #E8E6E0;
    border-radius: 8px;
    padding: 0.9rem 1rem;
    text-align: center;
  }
  .summary-value {
    font-size: 1.3rem;
    font-weight: 700;
    color: #1A1A1A;
  }
  .summary-label {
    font-size: 0.72rem;
    color: #9B9B9B;
    text-transform: uppercase;
    letter-spacing: 0.06em;
    margin-top: 0.2rem;
  }

  /* Streamlit button override */
  .stDownloadButton > button {
    background-color: #1A1A1A !important;
    color: white !important;
    border: none !important;
    border-radius: 6px !important;
    padding: 0.6rem 1.8rem !important;
    font-size: 0.9rem !important;
    font-weight: 500 !important;
    width: 100% !important;
  }
  .stDownloadButton > button:hover {
    background-color: #333333 !important;
  }
</style>
""", unsafe_allow_html=True)

# ── Constants ─────────────────────────────────────────────────────────────────
MAX_FILE_MB = 15
QUALITY_THRESHOLD = 50  # minimum meaningful words for text quality check
CONFIDENCE_THRESHOLD = 0.80  # below this, highlight cell yellow

# ── Claude client ─────────────────────────────────────────────────────────────
@st.cache_resource
def get_client():
    api_key = os.environ.get("ANTHROPIC_API_KEY", "")
    if not api_key:
        try:
            from dotenv import load_dotenv
            load_dotenv()
            api_key = os.environ.get("ANTHROPIC_API_KEY", "")
        except ImportError:
            pass
    return anthropic.Anthropic(api_key=api_key)

# ── Stage 1: Extraction ───────────────────────────────────────────────────────
def extract_from_digital_pdf(file_bytes: bytes) -> str:
    """Extract text from a digital (non-scanned) PDF using pdfplumber."""
    text_parts = []
    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text()
            if page_text:
                text_parts.append(page_text)
            # Also try table extraction
            tables = page.extract_tables()
            for table in tables:
                for row in table:
                    clean_row = [str(c).strip() if c else "" for c in row]
                    text_parts.append(" | ".join(clean_row))
    return "\n".join(text_parts)


def extract_from_image_via_claude(client: anthropic.Anthropic, image_bytes: bytes, media_type: str) -> str:
    """Use Claude Vision to extract text from a scanned PDF page or image."""
    b64 = base64.standard_b64encode(image_bytes).decode("utf-8")
    response = client.messages.create(
        model="claude-sonnet-4-20250514",
        max_tokens=4096,
        messages=[{
            "role": "user",
            "content": [
                {
                    "type": "image",
                    "source": {"type": "base64", "media_type": media_type, "data": b64}
                },
                {
                    "type": "text",
                    "text": (
                        "This is a page from a commercial real estate rent roll document. "
                        "Extract ALL text content visible on this page, preserving table structure "
                        "as closely as possible. Use ' | ' to separate table columns and newlines "
                        "to separate rows. Include all numbers, dates, tenant names, and labels. "
                        "Do not summarize — output the raw extracted text only."
                    )
                }
            ]
        }]
    )
    return response.content[0].text


def pdf_to_images(file_bytes: bytes) -> list:
    """Convert PDF pages to PIL images."""
    try:
        from pdf2image import convert_from_bytes
        images = convert_from_bytes(file_bytes, dpi=200)
        return images
    except Exception as e:
        raise RuntimeError(f"Could not convert PDF to images: {e}. Make sure poppler is installed.")


def image_to_bytes(pil_image) -> bytes:
    buf = io.BytesIO()
    pil_image.save(buf, format="PNG")
    return buf.getvalue()


def is_scanned_pdf(file_bytes: bytes) -> bool:
    """Heuristic: if pdfplumber extracts very little text, it's likely scanned."""
    try:
        text = extract_from_digital_pdf(file_bytes)
        word_count = len(text.split())
        return word_count < QUALITY_THRESHOLD
    except Exception:
        return True


def extract_text(client: anthropic.Anthropic, file_bytes: bytes, file_name: str, mime_type: str) -> tuple[str, bool]:
    """
    Returns (extracted_text, is_low_quality).
    """
    ext = Path(file_name).suffix.lower()

    # Excel
    if ext in (".xlsx", ".xls"):
        try:
            df = pd.read_excel(io.BytesIO(file_bytes), header=None)
            rows = []
            for _, row in df.iterrows():
                row_str = " | ".join([str(v).strip() for v in row if str(v).strip() not in ("", "nan", "None")])
                if row_str:
                    rows.append(row_str)
            text = "\n".join(rows)
            low_quality = len(text.split()) < QUALITY_THRESHOLD
            return text, low_quality
        except Exception as e:
            raise RuntimeError(f"Could not read Excel file: {e}")

    # Image (PNG, JPG, JPEG)
    if ext in (".png", ".jpg", ".jpeg"):
        img_media = "image/png" if ext == ".png" else "image/jpeg"
        text = extract_from_image_via_claude(client, file_bytes, img_media)
        low_quality = len(text.split()) < QUALITY_THRESHOLD
        return text, low_quality

    # PDF
    if ext == ".pdf":
        if is_scanned_pdf(file_bytes):
            # Scanned — use Vision
            try:
                images = pdf_to_images(file_bytes)
                text_parts = []
                for img in images:
                    img_bytes = image_to_bytes(img)
                    page_text = extract_from_image_via_claude(client, img_bytes, "image/png")
                    text_parts.append(page_text)
                text = "\n\n--- PAGE BREAK ---\n\n".join(text_parts)
            except RuntimeError:
                # Fallback: try pdfplumber anyway
                text = extract_from_digital_pdf(file_bytes)
        else:
            text = extract_from_digital_pdf(file_bytes)

        low_quality = len(text.split()) < QUALITY_THRESHOLD
        return text, low_quality

    raise ValueError(f"Unsupported file type: {ext}")


# ── Stage 2: Structuring ──────────────────────────────────────────────────────
SYSTEM_PROMPT = """You are a commercial real estate data extraction specialist. Your job is to parse rent roll documents and return perfectly structured JSON.

CRITICAL: Return ONLY valid JSON. No preamble, no explanation, no markdown code fences. Just the raw JSON object.

Output this exact JSON structure:
{
  "rows": [
    {
      "tenant_name": "string or VACANT",
      "unit_suite": "string or null",
      "sf": "number or null",
      "lease_start": "YYYY-MM-DD or null",
      "lease_end": "YYYY-MM-DD or null",
      "monthly_rent": "number or null",
      "annual_rent": "number or null",
      "rent_psf": "number or null",
      "escalation": "string or null",
      "lease_type": "Gross or Net or NNN or Modified Gross or null",
      "notes": "string or null",
      "confidence": "number between 0.0 and 1.0"
    }
  ]
}

RULES:
1. One object per tenant row. Skip header rows and summary/total rows.
2. For VACANT suites: set tenant_name to "VACANT", monthly_rent and annual_rent to 0.
3. Rent normalization: if only one rent figure is given, calculate the other (monthly * 12 = annual). If a figure looks annual when it should be monthly (e.g., $48,000 for a 1,000 SF suite where market is ~$4/SF/mo), flag it in notes and use your best judgment.
4. Rent PSF: calculate as annual_rent / sf if both are available. Otherwise null.
5. Date format: convert all dates to YYYY-MM-DD. If only month/year given, use the 1st of the month.
6. Confidence: assign per-row. Use 1.0 for clean data, lower for ambiguous data. Flag anything below 0.8 in notes.
7. Missing fields: use null. Do not invent data.
8. Anomalies to note in the notes field:
   - Lease end before lease start
   - Rent figure that looks like it may be annual instead of monthly (or vice versa)
   - Suspiciously high or low rent relative to SF
   - Any unclear or ambiguous value
9. Escalation: capture as written (e.g., "3% annually", "$1.00/SF/yr", "CPI"). Use null if not present."""

USER_PROMPT_TEMPLATE = """Parse this rent roll document into the required JSON format.

SOURCE DOCUMENT TEXT:
---
{extracted_text}
---

Remember: Return ONLY the JSON object. Nothing else."""


def structure_data(client: anthropic.Anthropic, extracted_text: str) -> list[dict]:
    """Call Claude to structure the extracted text into rent roll rows."""
    response = client.messages.create(
        model="claude-sonnet-4-20250514",
        max_tokens=8192,
        system=SYSTEM_PROMPT,
        messages=[{
            "role": "user",
            "content": USER_PROMPT_TEMPLATE.format(extracted_text=extracted_text[:50000])
        }]
    )

    raw = response.content[0].text.strip()

    # Strip any accidental markdown fences
    raw = re.sub(r"^```json\s*", "", raw)
    raw = re.sub(r"^```\s*", "", raw)
    raw = re.sub(r"\s*```$", "", raw)
    raw = raw.strip()

    try:
        data = json.loads(raw)
        return data.get("rows", [])
    except json.JSONDecodeError as e:
        raise ValueError(f"Claude returned invalid JSON: {e}\n\nRaw response (first 500 chars):\n{raw[:500]}")


# ── Excel builder ─────────────────────────────────────────────────────────────
COLUMNS = [
    ("Tenant Name", "tenant_name"),
    ("Unit / Suite #", "unit_suite"),
    ("SF", "sf"),
    ("Lease Start", "lease_start"),
    ("Lease End", "lease_end"),
    ("Monthly Base Rent ($)", "monthly_rent"),
    ("Annual Base Rent ($)", "annual_rent"),
    ("Rent PSF (Annual)", "rent_psf"),
    ("Escalation", "escalation"),
    ("Lease Type", "lease_type"),
    ("Notes / Flags", "notes"),
]

YELLOW_FILL = PatternFill(start_color="FFFDE7", end_color="FFFDE7", fill_type="solid")
HEADER_FILL = PatternFill(start_color="1A1A1A", end_color="1A1A1A", fill_type="solid")
VACANT_FILL = PatternFill(start_color="F5F5F5", end_color="F5F5F5", fill_type="solid")
SUMMARY_FILL = PatternFill(start_color="EEF2F5", end_color="EEF2F5", fill_type="solid")

THIN_BORDER = Border(
    left=Side(style="thin", color="E0E0E0"),
    right=Side(style="thin", color="E0E0E0"),
    top=Side(style="thin", color="E0E0E0"),
    bottom=Side(style="thin", color="E0E0E0"),
)


def safe_num(val):
    try:
        return float(val) if val is not None else None
    except (ValueError, TypeError):
        return None


def build_excel(rows: list[dict], original_filename: str) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Rent Roll"

    # ── Header row ──
    header_font = Font(color="FFFFFF", bold=True, size=10, name="Calibri")
    for col_idx, (header, _) in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.fill = HEADER_FILL
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER

    ws.row_dimensions[1].height = 30

    # ── Data rows ──
    totals = {"sf": 0, "monthly_rent": 0, "annual_rent": 0, "tenant_count": 0, "vacant_count": 0}

    for row_idx, row_data in enumerate(rows, start=2):
        confidence = float(row_data.get("confidence", 1.0))
        low_confidence = confidence < CONFIDENCE_THRESHOLD
        is_vacant = str(row_data.get("tenant_name", "")).upper() == "VACANT"

        for col_idx, (_, key) in enumerate(COLUMNS, start=1):
            val = row_data.get(key)

            # Format numbers nicely
            if key in ("monthly_rent", "annual_rent") and val is not None:
                val = safe_num(val)
                if val is not None:
                    val = round(val, 2)
            elif key == "sf" and val is not None:
                val = safe_num(val)
                if val is not None:
                    val = int(val)
            elif key == "rent_psf" and val is not None:
                val = safe_num(val)
                if val is not None:
                    val = round(val, 2)

            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.font = Font(size=10, name="Calibri")
            cell.alignment = Alignment(vertical="center", wrap_text=(key == "notes"))
            cell.border = THIN_BORDER

            # Highlighting
            if is_vacant:
                cell.fill = VACANT_FILL
                cell.font = Font(size=10, name="Calibri", color="888888", italic=True)
            elif low_confidence:
                cell.fill = YELLOW_FILL

            # Currency formatting
            if key in ("monthly_rent", "annual_rent", "rent_psf") and val is not None:
                cell.number_format = '$#,##0.00'
            elif key == "sf" and val is not None:
                cell.number_format = '#,##0'

        # Accumulate totals
        if is_vacant:
            totals["vacant_count"] += 1
        else:
            totals["tenant_count"] += 1

        sf_val = safe_num(row_data.get("sf"))
        if sf_val:
            totals["sf"] += sf_val

        mr_val = safe_num(row_data.get("monthly_rent"))
        if mr_val:
            totals["monthly_rent"] += mr_val

        ar_val = safe_num(row_data.get("annual_rent"))
        if ar_val:
            totals["annual_rent"] += ar_val

    # ── Summary row ──
    summary_row = len(rows) + 2
    ws.row_dimensions[summary_row].height = 24

    summary_font = Font(bold=True, size=10, name="Calibri")
    summary_data = {
        "tenant_name": f"TOTALS  ({totals['tenant_count']} tenants, {totals['vacant_count']} vacant)",
        "sf": int(totals["sf"]) if totals["sf"] else None,
        "monthly_rent": round(totals["monthly_rent"], 2) if totals["monthly_rent"] else None,
        "annual_rent": round(totals["annual_rent"], 2) if totals["annual_rent"] else None,
    }

    for col_idx, (_, key) in enumerate(COLUMNS, start=1):
        val = summary_data.get(key)
        cell = ws.cell(row=summary_row, column=col_idx, value=val)
        cell.fill = SUMMARY_FILL
        cell.font = summary_font
        cell.alignment = Alignment(vertical="center")
        cell.border = THIN_BORDER

        if key in ("monthly_rent", "annual_rent") and val is not None:
            cell.number_format = '$#,##0.00'
        elif key == "sf" and val is not None:
            cell.number_format = '#,##0'

    # ── Column widths ──
    col_widths = [28, 12, 10, 13, 13, 20, 20, 14, 18, 14, 40]
    for i, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = width

    # ── Freeze top row ──
    ws.freeze_panes = "A2"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ── Helpers ───────────────────────────────────────────────────────────────────
def rows_to_preview_df(rows: list[dict]) -> pd.DataFrame:
    records = []
    for r in rows[:10]:
        records.append({
            "Tenant": r.get("tenant_name", ""),
            "Unit": r.get("unit_suite", ""),
            "SF": r.get("sf"),
            "Lease Start": r.get("lease_start", ""),
            "Lease End": r.get("lease_end", ""),
            "Monthly Rent": r.get("monthly_rent"),
            "Annual Rent": r.get("annual_rent"),
            "Notes": r.get("notes", ""),
        })
    return pd.DataFrame(records)


def compute_summary(rows: list[dict]) -> dict:
    tenants = [r for r in rows if str(r.get("tenant_name", "")).upper() != "VACANT"]
    vacants = [r for r in rows if str(r.get("tenant_name", "")).upper() == "VACANT"]
    total_sf = sum(safe_num(r.get("sf")) or 0 for r in rows)
    total_annual = sum(safe_num(r.get("annual_rent")) or 0 for r in rows)
    return {
        "tenants": len(tenants),
        "vacants": len(vacants),
        "total_sf": int(total_sf),
        "total_annual": total_annual,
    }


# ── Main UI ───────────────────────────────────────────────────────────────────
def main():
    # Header
    st.markdown("""
    <div class="rra-header">
      <div class="rra-title">⚗️ Rent Roll Alchemy</div>
      <div class="rra-tagline">Upload a rent roll in any format. Get a clean, analysis-ready Excel file in under 90 seconds.</div>
    </div>
    """, unsafe_allow_html=True)

    uploaded_file = st.file_uploader(
        "Drop your file here",
        type=["pdf", "png", "jpg", "jpeg", "xlsx", "xls"],
        label_visibility="collapsed",
    )
    st.markdown('<div class="upload-hint">Accepts PDFs (digital or scanned), images, and Excel files. Max 15MB.</div>', unsafe_allow_html=True)

    if not uploaded_file:
        return

    # File size check
    file_bytes = uploaded_file.read()
    file_mb = len(file_bytes) / (1024 * 1024)
    if file_mb > MAX_FILE_MB:
        st.markdown(f'<div class="status-box status-error">File too large ({file_mb:.1f} MB). Please upload a file under {MAX_FILE_MB} MB.</div>', unsafe_allow_html=True)
        return

    client = get_client()

    # ── Stage 1: Extract ──
    status = st.empty()
    status.markdown('<div class="status-box">⏳ Extracting text from document...</div>', unsafe_allow_html=True)

    try:
        extracted_text, low_quality = extract_text(
            client, file_bytes, uploaded_file.name,
            uploaded_file.type or "application/octet-stream"
        )
    except Exception as e:
        status.markdown(f'<div class="status-box status-error">Extraction failed: {e}</div>', unsafe_allow_html=True)
        return

    if low_quality:
        st.markdown(
            '<div class="status-box status-warning">⚠️ The document quality may be too low for reliable extraction. Results may be incomplete. Review the output carefully before use.</div>',
            unsafe_allow_html=True
        )

    # ── Stage 2: Structure ──
    status.markdown('<div class="status-box">🔍 Structuring data and normalizing fields...</div>', unsafe_allow_html=True)

    try:
        rows = structure_data(client, extracted_text)
    except Exception as e:
        status.markdown(f'<div class="status-box status-error">Structuring failed: {e}</div>', unsafe_allow_html=True)
        return

    if not rows:
        status.markdown('<div class="status-box status-error">No rent roll data found in this document. Check that it contains a tenant/lease table.</div>', unsafe_allow_html=True)
        return

    # ── Stage 3: Build Excel ──
    status.markdown('<div class="status-box">📊 Building Excel file...</div>', unsafe_allow_html=True)

    try:
        excel_bytes = build_excel(rows, uploaded_file.name)
    except Exception as e:
        status.markdown(f'<div class="status-box status-error">Excel build failed: {e}</div>', unsafe_allow_html=True)
        return

    status.empty()

    # ── Summary cards ──
    summary = compute_summary(rows)
    st.markdown(f"""
    <div class="summary-grid">
      <div class="summary-card">
        <div class="summary-value">{summary['tenants']}</div>
        <div class="summary-label">Tenants</div>
      </div>
      <div class="summary-card">
        <div class="summary-value">{summary['vacants']}</div>
        <div class="summary-label">Vacant</div>
      </div>
      <div class="summary-card">
        <div class="summary-value">{summary['total_sf']:,}</div>
        <div class="summary-label">Total SF</div>
      </div>
      <div class="summary-card">
        <div class="summary-value">${summary['total_annual']:,.0f}</div>
        <div class="summary-label">Annual Base Rent</div>
      </div>
    </div>
    """, unsafe_allow_html=True)

    # ── Preview table ──
    st.markdown('<div class="preview-label">Preview (first 10 rows)</div>', unsafe_allow_html=True)
    preview_df = rows_to_preview_df(rows)
    st.dataframe(preview_df, use_container_width=True, hide_index=True)

    if len(rows) > 10:
        st.markdown(f'<div class="upload-hint">Showing 10 of {len(rows)} rows. Full data in the Excel download.</div>', unsafe_allow_html=True)

    # ── Confidence callout ──
    flagged = [r for r in rows if float(r.get("confidence", 1.0)) < CONFIDENCE_THRESHOLD]
    if flagged:
        st.markdown(
            f'<div class="status-box status-warning">⚠️ {len(flagged)} row(s) had lower extraction confidence and are highlighted yellow in the Excel file. Review the Notes column for details.</div>',
            unsafe_allow_html=True
        )

    # ── Download ──
    date_str = datetime.now().strftime("%Y%m%d")
    stem = Path(uploaded_file.name).stem
    out_filename = f"{stem}_processed_{date_str}.xlsx"

    st.download_button(
        label="Download Clean Excel",
        data=excel_bytes,
        file_name=out_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    st.markdown(
        '<div style="text-align:center; margin-top:0.8rem;">'
        '<a class="feedback-link" href="mailto:feedback@rentrollalchemy.com">Flag an error</a>'
        '</div>',
        unsafe_allow_html=True
    )


if __name__ == "__main__":
    main()
