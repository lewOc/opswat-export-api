# OPSWAT Export API

Standalone rendering service for reusable OPSWAT-branded exports.

It accepts structured JSON from internal tools and returns branded artifacts, starting with PowerPoint decks.

## What It Does

- `POST /api/exports/account-map-deck` renders a full account map into a PPTX deck.
- `POST /api/exports/use-case-slide` renders one use case into a small PPTX export.
- `POST /api/exports/diagram-slide` renders diagram context into a branded PPTX export.
- `GET /api/files/{filename}` downloads generated PPTX files.
- `GET /api/exports/{filename}` returns export metadata.

This service does not call AI models and does not research accounts. It only renders content supplied by callers.

## Setup

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
cp .env.example .env
```

Set the corporate template path:

```text
PRESENTATION_TEMPLATE_PATH=/Users/lewis/Documents/presentation_template.pptx
```

The current deck renderer uses the Codex artifact-tool package. If Node cannot resolve it by package name, set:

```text
ARTIFACT_TOOL_MODULE=/absolute/path/to/@oai/artifact-tool/dist/artifact_tool.mjs
```

## Run

```bash
.venv/bin/uvicorn api:app --host 127.0.0.1 --port 8040 --reload
```

Open:

```text
http://127.0.0.1:8040/docs
```

## Account Map Deck Example

```bash
curl -s -X POST http://127.0.0.1:8040/api/exports/account-map-deck \
  -H "Content-Type: application/json" \
  -d '{
    "content": {
      "target_account": {
        "name": "Example Energy",
        "sector": "Energy utility",
        "summary": "Example account map.",
        "sales_thesis": "Secure OT file movement and removable media workflows."
      },
      "account_signals": [],
      "research_evidence": [],
      "recommended_use_cases": [],
      "buyer_map": [],
      "outreach": {}
    }
  }'
```

## Use Case Slide Example

```bash
curl -s -X POST http://127.0.0.1:8040/api/exports/use-case-slide \
  -H "Content-Type: application/json" \
  -d '{
    "account_name": "Example Energy",
    "account_sector": "Energy utility",
    "use_case": {
      "title": "Secure supplier file movement into OT",
      "priority": "high",
      "problem": "Suppliers need to move files into operational environments safely.",
      "account_trigger": "OT file exchange and removable media risk.",
      "business_value": "Reduces malware ingress risk and creates auditable transfer workflows.",
      "opswat_products": [
        {
          "product": "MetaDefender Managed File Transfer",
          "matched_capabilities": ["Secure file transfer", "Policy enforcement"]
        }
      ],
      "discovery_questions": [
        "Who owns supplier file transfer into OT today?",
        "Where are files scanned before release?"
      ]
    }
  }'
```

## Environment

```text
EXPORT_OUTPUT_DIR=outputs/exports
EXPORT_WORK_DIR=work
PRESENTATION_TEMPLATE_PATH=/path/to/presentation_template.pptx
NODE_BIN=node
ARTIFACT_TOOL_MODULE=
APP_BASE_URL=
```

## Notes

- Generated files are ignored by git under `outputs/` and `work/`.
- V1 reuses the existing account-map PowerPoint renderer so we can centralize export behavior quickly.
- The diagram-slide endpoint currently packages diagram context into the branded export shape. Direct SVG/PNG placement is the next renderer improvement.
