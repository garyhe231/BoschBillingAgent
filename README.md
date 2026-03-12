# Bosch Billing Packet Agent

A Claude AI agent that automates Bosch billing packet preparation — converting Excel CIPLs to PDF, renaming files to Bosch's required naming convention, zipping each packet, and uploading to either the FCC or Way portal via Playwright browser automation.

Part of the [Project Umbra](https://github.com/garyhe231/UmbraDashboard) freight automation suite.

---

## The Problem

Bosch requires billing packets submitted through two separate portals (FCC and Way) in a specific PDF naming format. Operators manually convert Excel source documents to PDF, rename them, zip each packet, and upload one by one. With multiple shipments per week split across two portals, this is repetitive and error-prone.

---

## What It Does

Six tools run in sequence per shipment:

| Step | Tool | Output |
|---|---|---|
| 1 | `load_manifest` | Bosch shipments with source documents, invoice numbers, and target portals |
| 2 | `convert_excel_to_pdf` | Converts Excel CIPL to PDF (LibreOffice first, ReportLab fallback) |
| 3 | `rename_billing_packet` | Renames PDF to Bosch required naming convention |
| 4 | `build_billing_packet` | Zips the renamed PDF into a per-shipment packet |
| 5 | `upload_to_portal` | Playwright automation — logs in to FCC or Way portal, uploads ZIP, screenshots result |
| 6 | `export_summary` | Writes `output/bosch_billing_summary.csv` |

---

## Naming Convention

All billing packet PDFs are renamed to:

```
BOSCH_{FLEX_ID}_{MODE}_{YYYYMMDD}.pdf
```

Example: `BOSCH_FLX-10023451_OCEAN_FCL_20260307.pdf`

Each shipment gets its own ZIP with the same base name: `BOSCH_FLX-10023451_OCEAN_FCL_20260307.zip`

---

## Portal Routing

Shipments are routed to either **FCC** or **Way** portal based on the `platform` field in the manifest. The agent handles both in a single run, uploading each packet to its correct destination.

---

## PDF Conversion

Excel → PDF conversion tries two methods in order:

1. **LibreOffice headless** — `libreoffice --headless --convert-to pdf` (preferred, requires LibreOffice installed)
2. **ReportLab fallback** — renders a structured PDF from the shipment data when LibreOffice is unavailable

---

## Output Files

```
output/
├── BOSCH_*.pdf                     # Renamed billing packet PDFs
├── BOSCH_*.zip                     # Per-shipment billing packet ZIPs
├── bosch_billing_summary.csv       # Summary of all packets generated and uploaded
├── fcc_before_upload_*.png         # Pre-upload screenshot per shipment (FCC portal)
├── fcc_after_upload_*.png          # Post-upload confirmation screenshot (FCC portal)
├── way_before_upload_*.png         # Pre-upload screenshot per shipment (Way portal)
└── way_after_upload_*.png          # Post-upload confirmation screenshot (Way portal)
```

### `bosch_billing_summary.csv` columns
`flex_id`, `invoice_number`, `mode`, `platform`, `total_usd`, `required_pdf_name`, `pdf_created`, `zip_created`

---

## Usage

### Requirements

```bash
pip3 install anthropic openpyxl reportlab playwright
playwright install chromium
```

### Run (generate mock data + run agent)

```bash
python3 run.py
```

### Other modes

```bash
python3 run.py --mock    # generate mock source documents and manifest only
python3 run.py --agent   # run agent only (data/manifest.json must exist)
```

---

## Mock Data

`mock_data.py` generates:

- `data/manifest.json` — ~8 Bosch shipments split between FCC and Way portals, with invoice numbers and line items
- `data/source_docs/` — placeholder Excel files to simulate the source CIPL documents

---

## Project Structure

```
BoschBillingAgent/
├── agent.py        # Claude tool-use loop (Anthropic SDK / AWS Bedrock)
├── tools.py        # 6 tool implementations + dual-portal Playwright upload
├── mock_data.py    # Generates manifest and source Excel files
└── run.py          # Entry point with --mock / --agent flags
```

---

## Auth

Uses AWS Bedrock by default (no API key needed if AWS credentials are configured). Set `ANTHROPIC_API_KEY` to use the Anthropic API directly instead.

---

## Dashboard

This agent is integrated into the [Project Umbra Dashboard](https://github.com/garyhe231/UmbraDashboard). The dashboard reads `output/bosch_billing_summary.csv` and shows PDF/ZIP completion counts, total USD, and per-portal breakdown with ✓/✗ status per shipment.
