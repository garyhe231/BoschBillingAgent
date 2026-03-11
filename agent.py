"""
Bosch Billing Packet Agent
Uses Claude with tool use to automate the full Bosch billing packet workflow:
  1. Load manifest — get all Bosch shipments with source documents
  2. Convert Excel CIPLs to PDF
  3. Rename each PDF to Bosch's required naming convention
  4. Build billing packet ZIP per shipment
  5. Upload each packet to the correct portal (FCC or Way)
  6. Export summary CSV

Solves Project Umbra finding 2.5: operators manually download Excel CIPLs,
convert to PDF outside the system, re-upload, then re-generate and rename
billing packets before portal upload.
"""

import json
import os
import anthropic
import tools

if os.environ.get("ANTHROPIC_API_KEY"):
    client = anthropic.Anthropic()
    MODEL = "claude-opus-4-6"
else:
    client = anthropic.AnthropicBedrock(aws_region="us-east-1")
    MODEL = "arn:aws:bedrock:us-east-1:013986332596:application-inference-profile/gdsg22td462g"

# ── Tool definitions ─────────────────────────────────────────────────────────

TOOLS = [
    {
        "name": "load_manifest",
        "description": "Load the Bosch shipment manifest to get all pending billing packets, source documents, and required naming conventions.",
        "input_schema": {"type": "object", "properties": {}, "required": []},
    },
    {
        "name": "convert_excel_to_pdf",
        "description": "Convert the Excel CIPL (Commercial Invoice & Packing List) for a shipment to PDF format.",
        "input_schema": {
            "type": "object",
            "properties": {
                "flex_id": {"type": "string", "description": "Flexport shipment ID"},
            },
            "required": ["flex_id"],
        },
    },
    {
        "name": "rename_billing_packet",
        "description": "Rename the converted PDF to Bosch's required naming convention: BOSCH_{FLEX_ID}_{MODE}_{DATE}.pdf",
        "input_schema": {
            "type": "object",
            "properties": {
                "flex_id":          {"type": "string", "description": "Flexport shipment ID"},
                "current_filename": {"type": "string", "description": "Current filename of the converted PDF in output/"},
            },
            "required": ["flex_id", "current_filename"],
        },
    },
    {
        "name": "build_billing_packet",
        "description": "Assemble the renamed PDF into a billing packet ZIP for the shipment.",
        "input_schema": {
            "type": "object",
            "properties": {
                "flex_id": {"type": "string", "description": "Flexport shipment ID"},
            },
            "required": ["flex_id"],
        },
    },
    {
        "name": "upload_to_portal",
        "description": "Upload the billing packet ZIP to the correct Bosch portal (FCC or Way) using browser automation.",
        "input_schema": {
            "type": "object",
            "properties": {
                "flex_id":  {"type": "string", "description": "Flexport shipment ID"},
                "zip_path": {"type": "string", "description": "Path to the billing packet ZIP file"},
                "platform": {"type": "string", "description": "Target portal: 'FCC' or 'Way'"},
            },
            "required": ["flex_id", "zip_path", "platform"],
        },
    },
    {
        "name": "export_summary",
        "description": "Export a CSV summary of all billing packets generated, renamed, and uploaded.",
        "input_schema": {"type": "object", "properties": {}, "required": []},
    },
]

# ── Tool dispatcher ──────────────────────────────────────────────────────────

def dispatch(tool_name: str, tool_input: dict) -> str:
    fn = {
        "load_manifest":        tools.load_manifest,
        "convert_excel_to_pdf": tools.convert_excel_to_pdf,
        "rename_billing_packet":tools.rename_billing_packet,
        "build_billing_packet": tools.build_billing_packet,
        "upload_to_portal":     tools.upload_to_portal,
        "export_summary":       tools.export_summary,
    }.get(tool_name)

    if fn is None:
        return json.dumps({"error": f"Unknown tool: {tool_name}"})
    try:
        result = fn(**tool_input)
        return json.dumps(result, indent=2)
    except Exception as e:
        return json.dumps({"error": str(e)})


# ── Agent loop ───────────────────────────────────────────────────────────────

SYSTEM_PROMPT = """You are the Bosch Billing Packet Agent for Flexport.

Your job is to automate the full Bosch billing packet workflow:
1. Load the manifest to see all pending Bosch shipments
2. For each shipment: convert its Excel CIPL to PDF, rename to Bosch convention, build the billing packet ZIP
3. Upload each packet to the correct portal — FCC or Way (check the platform field per shipment)
4. Export a summary CSV

Process all shipments. For the portal upload step, process FCC shipments first, then Way.
After each step report progress briefly. At the end give a clean final summary.
Be concise and professional."""


def run_agent(user_message: str = "Process all Bosch billing packets."):
    print(f"\n{'='*60}")
    print("Bosch Billing Packet Agent")
    print(f"{'='*60}\n")

    messages = [{"role": "user", "content": user_message}]

    while True:
        response = client.messages.create(
            model=MODEL,
            max_tokens=4096,
            system=SYSTEM_PROMPT,
            tools=TOOLS,
            messages=messages,
        )

        for block in response.content:
            if hasattr(block, "text"):
                print(block.text)

        if response.stop_reason == "end_turn":
            break

        if response.stop_reason == "tool_use":
            tool_results = []
            for block in response.content:
                if block.type == "tool_use":
                    print(f"\n▶ {block.name}({json.dumps(block.input) if block.input else ''})")
                    result_str = dispatch(block.name, block.input)
                    result_data = json.loads(result_str)

                    if result_data.get("ok") is False:
                        print(f"  ✗ {result_data.get('error', 'Failed')}")
                    else:
                        _print_result_summary(block.name, result_data)

                    tool_results.append({
                        "type": "tool_result",
                        "tool_use_id": block.id,
                        "content": result_str,
                    })

            assistant_content = []
            for block in response.content:
                if block.type == "text":
                    assistant_content.append({"type": "text", "text": block.text})
                elif block.type == "tool_use":
                    assistant_content.append({
                        "type": "tool_use",
                        "id": block.id,
                        "name": block.name,
                        "input": block.input,
                    })

            messages.append({"role": "assistant", "content": assistant_content})
            messages.append({"role": "user", "content": tool_results})


def _print_result_summary(tool_name: str, result: dict):
    if tool_name == "load_manifest":
        print(f"  ✓ {result['shipment_count']} shipments | Platforms: {', '.join(result['platforms'])}")
    elif tool_name == "convert_excel_to_pdf":
        for c in result.get("converted", []):
            print(f"  ✓ {result['flex_id']}: {c['source']} → {c['pdf']} (via {c['method']})")
        for e in result.get("errors", []):
            print(f"  ✗ {e}")
    elif tool_name == "rename_billing_packet":
        print(f"  ✓ {result['flex_id']}: {result['original_name']} → {result['renamed_to']}")
    elif tool_name == "build_billing_packet":
        print(f"  ✓ {result['flex_id']}: {result['zip_name']} | {result['size_kb']} KB | → {result['platform']}")
    elif tool_name == "upload_to_portal":
        if result.get("ok"):
            print(f"  ✓ {result.get('platform')} upload OK")
            for step in result.get("steps", []):
                print(f"    · {step}")
        else:
            print(f"  ✗ Upload failed: {result.get('error')}")
    elif tool_name == "export_summary":
        print(f"  ✓ {result['csv_path']} | {result['pdfs_created']} PDFs | {result['zips_created']} ZIPs")
        for platform, count in result.get("by_platform", {}).items():
            print(f"    · {platform}: {count} shipments")
