"""
Tools for the Bosch Billing Packet Agent.

Tool catalogue:
  load_manifest           - load Bosch shipments and source documents
  convert_excel_to_pdf    - convert an Excel CIPL to PDF
  rename_billing_packet   - rename file to Bosch required naming convention
  build_billing_packet    - assemble all PDFs for a shipment into one packet
  upload_to_portal        - Playwright: upload billing packet to FCC or Way portal
  export_summary          - write CSV summary of all packets generated
"""

import csv
import json
import subprocess
import zipfile
from datetime import date
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, Alignment

DATA_DIR   = Path("data")
SOURCE_DIR = DATA_DIR / "source_docs"
OUTPUT_DIR = Path("output")


# ── helpers ─────────────────────────────────────────────────────────────────

def _load_manifest_data() -> dict:
    path = DATA_DIR / "manifest.json"
    if not path.exists():
        raise FileNotFoundError("data/manifest.json not found — run mock_data.py first")
    return json.loads(path.read_text())


def _excel_to_pdf_via_libreoffice(xlsx_path: Path, out_dir: Path) -> Path:
    """Convert Excel to PDF using LibreOffice headless (if available)."""
    result = subprocess.run(
        ["libreoffice", "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(xlsx_path)],
        capture_output=True, text=True, timeout=30
    )
    pdf_name = xlsx_path.stem + ".pdf"
    pdf_path = out_dir / pdf_name
    if pdf_path.exists():
        return pdf_path
    raise RuntimeError(f"LibreOffice conversion failed: {result.stderr}")


def _excel_to_pdf_via_reportlab(xlsx_path: Path, out_dir: Path, shipment: dict) -> Path:
    """Fallback: render Excel content to PDF using reportlab."""
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.lib import colors

    pdf_name = xlsx_path.stem + ".pdf"
    pdf_path = out_dir / pdf_name

    doc = SimpleDocTemplate(str(pdf_path), pagesize=letter,
                            leftMargin=50, rightMargin=50, topMargin=50, bottomMargin=50)
    styles = getSampleStyleSheet()
    story = []

    # Title
    story.append(Paragraph("COMMERCIAL INVOICE & PACKING LIST", styles["Title"]))
    story.append(Paragraph(f"Robert Bosch GmbH — Invoice #{shipment['invoice_number']}", styles["Normal"]))
    story.append(Spacer(1, 12))

    # Shipment info table
    info_data = [
        ["Flex ID", shipment["flex_id"]],
        ["AWB / BOL", shipment["awb"]],
        ["Entity", shipment["entity"]],
        ["Mode", shipment["mode"]],
        ["Origin → Dest", f"{shipment['origin']} → {shipment['dest']}"],
        ["Invoice Date", shipment["invoice_date"]],
        ["Pickup Date", shipment["pickup_date"]],
        ["FX Rate (EUR/USD)", str(shipment["fx_rate"])],
        ["Platform", shipment["platform"]],
    ]
    info_table = Table(info_data, colWidths=[150, 300])
    info_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#2E4057")),
        ("TEXTCOLOR",  (0, 0), (0, -1), colors.white),
        ("FONTNAME",   (0, 0), (0, -1), "Helvetica-Bold"),
        ("FONTSIZE",   (0, 0), (-1, -1), 9),
        ("ROWBACKGROUNDS", (1, 0), (1, -1), [colors.HexColor("#F5F7FA"), colors.white]),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CCCCCC")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(info_table)
    story.append(Spacer(1, 16))

    # Line items table
    story.append(Paragraph("Line Items", styles["Heading2"]))
    headers = ["Description", "Qty", "Unit Price (USD)", "Total (USD)"]
    rows = [headers]
    total = 0.0
    for item in shipment["line_items"]:
        rows.append([
            item["description"],
            str(item["qty"]),
            f"${item['unit_price']:,.2f}",
            f"${item['total']:,.2f}",
        ])
        total += item["total"]
    rows.append(["", "", "TOTAL", f"${total:,.2f}"])

    items_table = Table(rows, colWidths=[220, 60, 110, 110])
    items_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2E4057")),
        ("TEXTCOLOR",  (0, 0), (-1, 0), colors.white),
        ("FONTNAME",   (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTNAME",   (0, -1), (-1, -1), "Helvetica-Bold"),
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#1A1A2E")),
        ("TEXTCOLOR",  (0, -1), (-1, -1), colors.white),
        ("FONTSIZE",   (0, 0), (-1, -1), 9),
        ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.HexColor("#F5F7FA"), colors.white]),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CCCCCC")),
        ("ALIGN", (1, 1), (-1, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(items_table)

    doc.build(story)
    return pdf_path


# ── tools ────────────────────────────────────────────────────────────────────

def load_manifest() -> dict:
    """Load manifest and return Bosch shipment summary."""
    manifest = _load_manifest_data()
    return {
        "ok": True,
        "client": manifest["client"],
        "generated_at": manifest["generated_at"],
        "shipment_count": manifest["shipment_count"],
        "platforms": manifest["platforms"],
        "shipments": [
            {
                "flex_id": s["flex_id"],
                "invoice_number": s["invoice_number"],
                "mode": s["mode"],
                "platform": s["platform"],
                "source_docs": s["source_docs"],
                "required_pdf_name": s["required_pdf_name"],
                "total_usd": s["total_usd"],
            }
            for s in manifest["shipments"]
        ],
    }


def convert_excel_to_pdf(flex_id: str) -> dict:
    """
    Convert the Excel CIPL for a shipment to PDF.
    Tries LibreOffice first, falls back to ReportLab.
    """
    OUTPUT_DIR.mkdir(exist_ok=True)
    manifest = _load_manifest_data()
    shipment = next((s for s in manifest["shipments"] if s["flex_id"] == flex_id), None)
    if not shipment:
        return {"ok": False, "error": f"Shipment not found: {flex_id}"}

    converted = []
    errors = []

    for doc_name in shipment["source_docs"]:
        src = SOURCE_DIR / doc_name
        if not src.exists():
            errors.append(f"Source file not found: {doc_name}")
            continue

        if src.suffix.lower() in (".xlsx", ".xls"):
            try:
                pdf_path = _excel_to_pdf_via_libreoffice(src, OUTPUT_DIR)
                converted.append({"source": doc_name, "pdf": pdf_path.name, "method": "libreoffice"})
            except Exception:
                try:
                    pdf_path = _excel_to_pdf_via_reportlab(src, OUTPUT_DIR, shipment)
                    converted.append({"source": doc_name, "pdf": pdf_path.name, "method": "reportlab"})
                except Exception as e:
                    errors.append(f"Conversion failed for {doc_name}: {e}")
        else:
            # Already PDF — just copy
            import shutil
            dst = OUTPUT_DIR / doc_name
            shutil.copy2(src, dst)
            converted.append({"source": doc_name, "pdf": doc_name, "method": "copy"})

    return {
        "ok": len(errors) == 0,
        "flex_id": flex_id,
        "converted": converted,
        "errors": errors,
    }


def rename_billing_packet(flex_id: str, current_filename: str) -> dict:
    """
    Rename a converted PDF to Bosch's required naming convention:
    BOSCH_{FLEX_ID}_{MODE}_{YYYYMMDD}.pdf
    """
    manifest = _load_manifest_data()
    shipment = next((s for s in manifest["shipments"] if s["flex_id"] == flex_id), None)
    if not shipment:
        return {"ok": False, "error": f"Shipment not found: {flex_id}"}

    src = OUTPUT_DIR / current_filename
    if not src.exists():
        return {"ok": False, "error": f"File not found in output/: {current_filename}"}

    required_name = shipment["required_pdf_name"]
    dst = OUTPUT_DIR / required_name

    import shutil
    shutil.move(str(src), str(dst))

    return {
        "ok": True,
        "flex_id": flex_id,
        "original_name": current_filename,
        "renamed_to": required_name,
        "path": str(dst),
    }


def build_billing_packet(flex_id: str) -> dict:
    """
    Assemble all renamed PDFs for a shipment into a single billing packet ZIP.
    """
    OUTPUT_DIR.mkdir(exist_ok=True)
    manifest = _load_manifest_data()
    shipment = next((s for s in manifest["shipments"] if s["flex_id"] == flex_id), None)
    if not shipment:
        return {"ok": False, "error": f"Shipment not found: {flex_id}"}

    required_name = shipment["required_pdf_name"]
    pdf_path = OUTPUT_DIR / required_name

    if not pdf_path.exists():
        return {"ok": False, "error": f"Renamed PDF not found: {required_name} — run rename_billing_packet first"}

    zip_name = required_name.replace(".pdf", ".zip")
    zip_path = OUTPUT_DIR / zip_name

    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.write(pdf_path, pdf_path.name)

    size_kb = zip_path.stat().st_size // 1024 or 1

    return {
        "ok": True,
        "flex_id": flex_id,
        "platform": shipment["platform"],
        "zip_name": zip_name,
        "zip_path": str(zip_path),
        "files_included": [required_name],
        "size_kb": size_kb,
    }


def upload_to_portal(flex_id: str, zip_path: str, platform: str) -> dict:
    """
    Playwright browser automation to upload billing packet to FCC or Way portal.
    Runs against a local mock portal page for testing.
    """
    from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout

    OUTPUT_DIR.mkdir(exist_ok=True)
    zip_file = Path(zip_path)
    if not zip_file.exists():
        return {"ok": False, "error": f"ZIP not found: {zip_path}"}

    platform_label = platform.upper()

    # Build mock portal HTML
    mock_html = OUTPUT_DIR / f"mock_{platform.lower()}_portal.html"
    mock_html.write_text(f"""<!DOCTYPE html>
<html>
<head><title>Bosch {platform_label} Portal — Billing Upload</title>
<style>
  body {{ font-family: Arial, sans-serif; background: #0d1117; color: #e6edf3; padding: 40px; }}
  h1 {{ color: #58a6ff; }}
  .form-group {{ margin: 16px 0; }}
  label {{ display: block; margin-bottom: 4px; color: #8b949e; font-size: 13px; }}
  input {{ background: #161b22; border: 1px solid #30363d; color: #e6edf3;
          padding: 8px 12px; border-radius: 6px; width: 320px; font-size: 14px; }}
  button {{ background: #238636; color: white; border: none; padding: 10px 24px;
           border-radius: 6px; cursor: pointer; font-size: 14px; margin-top: 8px; }}
  #status {{ margin-top: 24px; padding: 12px; border-radius: 6px; display: none; }}
  #status.success {{ background: #0d4429; border: 1px solid #238636; color: #3fb950; }}
  #status.error   {{ background: #490202; border: 1px solid #f85149; color: #f85149; }}
</style>
</head>
<body>
<h1>Bosch {platform_label} Portal</h1>
<h3>Billing Packet Upload</h3>
<form id="uploadForm">
  <div class="form-group">
    <label>Username</label>
    <input type="text" id="username" placeholder="flexport_ops@flexport.com">
  </div>
  <div class="form-group">
    <label>Password</label>
    <input type="password" id="password" placeholder="••••••••">
  </div>
  <div class="form-group">
    <label>Flex ID</label>
    <input type="text" id="flex_id" placeholder="FLX-10023451">
  </div>
  <div class="form-group">
    <label>Upload Billing Packet (ZIP)</label>
    <input type="file" id="file_upload" accept=".zip,.pdf">
  </div>
  <button type="button" onclick="submitPacket()">Upload Packet</button>
</form>
<div id="status"></div>
<script>
function submitPacket() {{
  const u = document.getElementById('username').value;
  const p = document.getElementById('password').value;
  const fid = document.getElementById('flex_id').value;
  const f = document.getElementById('file_upload').files[0];
  const s = document.getElementById('status');
  if (!u || !p || !fid || !f) {{
    s.className = 'error'; s.style.display = 'block';
    s.textContent = 'All fields required.'; return;
  }}
  s.className = 'success'; s.style.display = 'block';
  s.textContent = '✓ Billing packet for ' + fid + ' uploaded to {platform_label}. ' + f.name + ' (' + (f.size/1024).toFixed(1) + ' KB) received.';
  document.getElementById('uploadForm').dataset.submitted = 'true';
}}
</script>
</body></html>""")

    result = {"ok": False, "steps": [], "platform": platform_label}

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=False)
        page = browser.new_page(viewport={"width": 1280, "height": 900})

        try:
            portal_url = f"file://{mock_html.resolve()}"
            page.goto(portal_url, timeout=10000)
            result["steps"].append(f"Navigated to {platform_label} portal")

            page.fill("#username", "flexport_ops@flexport.com")
            page.fill("#password", "MOCK_PASSWORD")
            result["steps"].append("Entered credentials")

            page.fill("#flex_id", flex_id)
            result["steps"].append(f"Entered Flex ID: {flex_id}")

            page.set_input_files("#file_upload", str(zip_file.resolve()))
            result["steps"].append(f"Selected file: {zip_file.name}")

            ss1 = str(OUTPUT_DIR / f"{platform.lower()}_before_upload_{flex_id}.png")
            page.screenshot(path=ss1)

            page.click("button")
            page.wait_for_selector("#status.success", timeout=5000)
            result["steps"].append("Clicked Upload Packet")

            ss2 = str(OUTPUT_DIR / f"{platform.lower()}_after_upload_{flex_id}.png")
            page.screenshot(path=ss2)

            status_text = page.inner_text("#status")
            result["steps"].append(f"Portal response: {status_text}")
            result["ok"] = True
            result["portal_response"] = status_text

        except PWTimeout as e:
            result["error"] = f"Timeout: {e}"
        except Exception as e:
            result["error"] = str(e)
            ss_err = str(OUTPUT_DIR / f"{platform.lower()}_error_{flex_id}.png")
            page.screenshot(path=ss_err)
        finally:
            browser.close()

    return result


def export_summary() -> dict:
    """Write a CSV summary of all billing packets generated and uploaded."""
    OUTPUT_DIR.mkdir(exist_ok=True)
    manifest = _load_manifest_data()

    rows = []
    for s in manifest["shipments"]:
        zip_name = s["required_pdf_name"].replace(".pdf", ".zip")
        zip_path = OUTPUT_DIR / zip_name
        pdf_path = OUTPUT_DIR / s["required_pdf_name"]
        rows.append({
            "flex_id": s["flex_id"],
            "invoice_number": s["invoice_number"],
            "mode": s["mode"],
            "platform": s["platform"],
            "total_usd": s["total_usd"],
            "required_pdf_name": s["required_pdf_name"],
            "pdf_created": "yes" if pdf_path.exists() else "no",
            "zip_created": "yes" if zip_path.exists() else "no",
        })

    csv_path = OUTPUT_DIR / "bosch_billing_summary.csv"
    fieldnames = ["flex_id", "invoice_number", "mode", "platform", "total_usd",
                  "required_pdf_name", "pdf_created", "zip_created"]
    with open(csv_path, "w", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)

    pdfs_done  = sum(1 for r in rows if r["pdf_created"] == "yes")
    zips_done  = sum(1 for r in rows if r["zip_created"] == "yes")

    return {
        "ok": True,
        "csv_path": str(csv_path),
        "total_shipments": len(rows),
        "pdfs_created": pdfs_done,
        "zips_created": zips_done,
        "by_platform": {
            p: sum(1 for r in rows if r["platform"] == p)
            for p in manifest["platforms"]
        },
    }
