# Rent Roll Alchemy ⚗️

> Upload messy. Download clean.

Upload a rent roll in any format — PDF (digital or scanned), image, or Excel — and get a clean, standardized, analysis-ready Excel file in under 90 seconds.

Built for CRE acquisitions and underwriting analysts who are tired of manual data entry before the real work starts.

---

## What it does

1. **Extracts** text from any rent roll format using `pdfplumber` (digital PDFs) or Claude Vision (scanned PDFs and images)
2. **Structures** the data using Claude into a standardized schema: tenant, unit, SF, lease dates, rent, escalation
3. **Flags anomalies** automatically: date reversals, rent magnitude mismatches, missing fields, vacant suites
4. **Outputs** a formatted Excel file with uncertain cells highlighted yellow and a summary row at the bottom

---

## Output columns

| Column | Description |
|---|---|
| Tenant Name | Tenant name, or VACANT |
| Unit / Suite # | Unit identifier |
| SF | Square footage |
| Lease Start | Normalized to YYYY-MM-DD |
| Lease End | Normalized to YYYY-MM-DD |
| Monthly Base Rent ($) | Monthly figure |
| Annual Base Rent ($) | Annual figure |
| Rent PSF (Annual) | Calculated: annual rent / SF |
| Escalation | As written in source |
| Lease Type | Gross / Net / NNN if determinable |
| Notes / Flags | Anomalies and low-confidence extractions |

---

## Deploying to Streamlit Community Cloud

1. Fork or push this repo to GitHub
2. Go to [share.streamlit.io](https://share.streamlit.io) and connect your repo
3. Set the main file path to `app.py`
4. Add your `ANTHROPIC_API_KEY` in **Settings > Secrets**:

```toml
ANTHROPIC_API_KEY = "sk-ant-..."
```

---

## Running locally

```bash
pip install -r requirements.txt

# macOS (for pdf2image / poppler)
brew install poppler

# Create .env file
echo "ANTHROPIC_API_KEY=sk-ant-..." > .env

streamlit run app.py
```

---

## Stack

- [Streamlit](https://streamlit.io) — UI and deployment
- [Anthropic Claude](https://anthropic.com) — document intelligence (claude-sonnet-4-20250514)
- `pdfplumber` — digital PDF text extraction
- `pdf2image` + `Pillow` — scanned PDF to image conversion
- `pandas` — Excel ingestion
- `openpyxl` — Excel output with formatting

---

Built by Lily Papadopoulos · [lilyp.ai](https://lilyp.ai)
