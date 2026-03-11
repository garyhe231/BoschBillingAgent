"""
Generate mock Bosch shipment data and source documents for testing.
Produces:
  - data/manifest.json            - list of Bosch shipments
  - data/source_docs/             - Excel CIPLs and other docs to be converted
"""

import json
import random
from pathlib import Path
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

DATA_DIR = Path("data")
SOURCE_DIR = DATA_DIR / "source_docs"

PLATFORMS = ["FCC", "Way"]   # Bosch uses FCC and Way portals
MODES = ["Ocean FCL", "Ocean LCL", "Air", "Buyer Console"]
ORIGINS = ["DEHAM", "CNSHA", "JPNRT", "INBOM", "MXMTY"]
DESTS   = ["USLAX", "USCHI", "USNYC", "USHOU"]
ENTITIES = ["Robert Bosch GmbH", "Bosch Automotive Service Solutions", "Bosch Canada"]
CONTAINERS = ["TCKU3456789", "MSCU1234567", "CMAU9876543", "HLXU2345678"]

def _rand_date(offset_min=-14, offset_max=0):
    d = date.today() + timedelta(days=random.randint(offset_min, offset_max))
    return d.strftime("%Y-%m-%d")

def _rand_flex_id():
    return f"FLX-{random.randint(10020000, 10029999)}"

def _rand_awb(mode):
    if "Air" in mode:
        return f"020-{random.randint(10000000, 99999999)}"
    return f"HLBL{random.randint(1000000, 9999999)}"


def _generate_cipl_excel(shipment: dict) -> Path:
    """Generate a mock Commercial Invoice & Packing List (CIPL) Excel file."""
    SOURCE_DIR.mkdir(parents=True, exist_ok=True)
    filename = f"CIPL_{shipment['flex_id']}.xlsx"
    path = SOURCE_DIR / filename

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "CIPL"

    # Header
    ws.merge_cells("A1:F1")
    ws["A1"].value = "COMMERCIAL INVOICE & PACKING LIST"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A1"].alignment = Alignment(horizontal="center")

    ws.merge_cells("A2:F2")
    ws["A2"].value = f"Robert Bosch GmbH — Invoice #{shipment['invoice_number']}"
    ws["A2"].alignment = Alignment(horizontal="center")

    # Shipment info
    info = [
        ("Flex ID", shipment["flex_id"]),
        ("AWB / BOL", shipment["awb"]),
        ("Entity", shipment["entity"]),
        ("Mode", shipment["mode"]),
        ("Origin", shipment["origin"]),
        ("Destination", shipment["dest"]),
        ("Invoice Date", shipment["invoice_date"]),
        ("Platform", shipment["platform"]),
    ]
    for row_idx, (label, value) in enumerate(info, start=4):
        ws.cell(row=row_idx, column=1, value=label).font = Font(bold=True)
        ws.cell(row=row_idx, column=2, value=value)

    # Line items
    ws.cell(row=13, column=1, value="Description").font = Font(bold=True)
    ws.cell(row=13, column=2, value="Qty").font = Font(bold=True)
    ws.cell(row=13, column=3, value="Unit Price (USD)").font = Font(bold=True)
    ws.cell(row=13, column=4, value="Total (USD)").font = Font(bold=True)

    total = 0.0
    for i, item in enumerate(shipment["line_items"], start=14):
        ws.cell(row=i, column=1, value=item["description"])
        ws.cell(row=i, column=2, value=item["qty"])
        ws.cell(row=i, column=3, value=item["unit_price"])
        ws.cell(row=i, column=4, value=item["total"])
        total += item["total"]

    ws.cell(row=14 + len(shipment["line_items"]), column=3, value="TOTAL").font = Font(bold=True)
    ws.cell(row=14 + len(shipment["line_items"]), column=4, value=round(total, 2)).font = Font(bold=True)

    wb.save(str(path))
    return path


def generate_manifest():
    shipments = []
    for i in range(8):
        mode = random.choice(MODES)
        flex_id = _rand_flex_id()
        n_items = random.randint(2, 5)
        line_items = []
        for j in range(n_items):
            qty = random.randint(1, 50)
            unit_price = round(random.uniform(20, 500), 2)
            line_items.append({
                "description": random.choice([
                    "Automotive Sensor Module", "Control Unit PCB", "Power Tool Component",
                    "Industrial Pump Housing", "Brake System Assembly", "Fuel Injection Part"
                ]),
                "qty": qty,
                "unit_price": unit_price,
                "total": round(qty * unit_price, 2),
            })
        total_usd = round(sum(i["total"] for i in line_items), 2)

        pickup_date = _rand_date(-10, -3)
        # Simulate FX rate (EUR/USD around 1.08)
        fx_rate = round(random.uniform(1.04, 1.12), 4)

        shipment = {
            "flex_id": flex_id,
            "invoice_number": f"BOSCH-INV-{random.randint(100000, 999999)}",
            "client": "Bosch",
            "entity": random.choice(ENTITIES),
            "mode": mode,
            "awb": _rand_awb(mode),
            "origin": random.choice(ORIGINS),
            "dest": random.choice(DESTS),
            "invoice_date": _rand_date(-7, 0),
            "pickup_date": pickup_date,
            "total_usd": total_usd,
            "total_eur": round(total_usd / fx_rate, 2),
            "fx_rate": fx_rate,
            "fx_currency": "EUR/USD",
            "platform": random.choice(PLATFORMS),
            "container_id": random.choice(CONTAINERS) if "Ocean" in mode else None,
            "cartage_rate": round(random.uniform(8.5, 14.5), 2),
            "cartage_unit": "cwt",
            "line_items": line_items,
            # Source doc (Excel CIPL) — will be filled after creation
            "source_docs": [f"CIPL_{flex_id}.xlsx"],
            # Required output naming convention: BOSCH_{FLEX_ID}_{MODE}_{DATE}.pdf
            "required_pdf_name": f"BOSCH_{flex_id}_{mode.replace(' ', '_')}_{_rand_date(-7,0).replace('-', '')}.pdf",
        }
        shipments.append(shipment)

    manifest = {
        "client": "Bosch",
        "generated_at": date.today().strftime("%Y-%m-%d"),
        "shipment_count": len(shipments),
        "platforms": PLATFORMS,
        "shipments": shipments,
    }
    return manifest


def setup_mock_data():
    DATA_DIR.mkdir(exist_ok=True)
    SOURCE_DIR.mkdir(parents=True, exist_ok=True)

    print("Generating Bosch mock data...")
    manifest = generate_manifest()

    for s in manifest["shipments"]:
        path = _generate_cipl_excel(s)
        print(f"  Created: {path}")

    manifest_path = DATA_DIR / "manifest.json"
    manifest_path.write_text(json.dumps(manifest, indent=2))
    print(f"  Created: {manifest_path}")
    print(f"\nShipments : {manifest['shipment_count']}")
    print(f"Platforms : {', '.join(manifest['platforms'])}")
    return manifest


if __name__ == "__main__":
    setup_mock_data()
