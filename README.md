# Bosch Billing Packet Agent

A Claude-powered agent that automates the full Bosch billing packet workflow for Flexport operators.

## Problem (Project Umbra finding 2.5)

Operators must manually:
1. Download Excel CIPLs from the shipment
2. Convert each Excel file to PDF outside the system
3. Re-upload the PDF to the shipment
4. Re-generate the billing packet
5. Rename the packet to Bosch's required naming convention on their local machine
6. Log into either the FCC or Way portal and upload

This takes significant time per shipment and is error-prone.

## What it does

1. **Load manifest** — reads all pending Bosch shipments and their source documents
2. **Convert Excel → PDF** — uses LibreOffice (if available) or ReportLab as fallback
3. **Rename** — renames each PDF to `BOSCH_{FLEX_ID}_{MODE}_{DATE}.pdf`
4. **Build billing packet** — zips each renamed PDF into a packet
5. **Upload to portal** — uses Playwright to upload to FCC or Way based on the shipment's platform
6. **Export summary** — writes `output/bosch_billing_summary.csv`

## Requirements

```
pip install anthropic openpyxl reportlab playwright
playwright install chromium
```

AWS credentials with Bedrock access, or set `ANTHROPIC_API_KEY`.

## Usage

```bash
# Generate mock data + run agent
python3 run.py

# Generate mock data only
python3 run.py --mock

# Run agent only (data must exist)
python3 run.py --agent
```

## Output

- `output/BOSCH_*.pdf` — renamed billing packet PDFs
- `output/BOSCH_*.zip` — billing packet ZIPs for portal upload
- `output/bosch_billing_summary.csv` — operator review summary
- `output/fcc_after_upload_*.png` / `output/way_after_upload_*.png` — upload screenshots

## Project structure

```
agent.py      — Claude tool-use agent loop
tools.py      — load_manifest, convert_excel_to_pdf, rename_billing_packet,
                 build_billing_packet, upload_to_portal, export_summary
mock_data.py  — generates 8 fake Bosch shipments with Excel CIPLs
run.py        — entry point
```
