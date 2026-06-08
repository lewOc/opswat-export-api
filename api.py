from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import time
from pathlib import Path
from typing import Any, Literal, Optional
from uuid import uuid4

from dotenv import load_dotenv
from fastapi import Body, FastAPI, HTTPException
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import FileResponse
from pydantic import BaseModel, Field


PROJECT = Path(__file__).resolve().parent
load_dotenv(PROJECT / ".env")

OUTPUT_DIR = Path(os.environ.get("EXPORT_OUTPUT_DIR", PROJECT / "outputs" / "exports"))
WORK_DIR = Path(os.environ.get("EXPORT_WORK_DIR", PROJECT / "work"))
DECK_SCRIPT = Path(os.environ.get("EXPORT_DECK_SCRIPT", PROJECT / "scripts" / "export_deck.mjs"))
TEMPLATE_PPTX = Path(os.environ.get("PRESENTATION_TEMPLATE_PATH", PROJECT / "templates" / "presentation_template.pptx"))
NODE_BIN = Path(os.environ.get("NODE_BIN") or shutil.which("node") or "node")
ARTIFACT_TOOL_MODULE = os.environ.get("ARTIFACT_TOOL_MODULE", "")

APP_BASE_URL = os.environ.get("APP_BASE_URL", "")


app = FastAPI(
    title="OPSWAT Export API",
    version="0.1.0",
    description="Reusable rendering service for OPSWAT account-map decks, use-case slides, and diagram slide exports.",
)


class ExportOptions(BaseModel):
    template: str = Field(default="opswat-corporate", max_length=80)
    format: Literal["pptx"] = "pptx"
    filename_prefix: Optional[str] = Field(default=None, max_length=120)


class AccountMapDeckRequest(BaseModel):
    content: dict[str, Any] = Field(..., description="Full account-map JSON content.")
    options: ExportOptions = Field(default_factory=ExportOptions)


class UseCaseSlideRequest(BaseModel):
    account_name: str = Field(default="Account", max_length=180)
    account_sector: str = Field(default="", max_length=220)
    use_case: dict[str, Any] = Field(..., description="One recommended_use_cases-style object.")
    options: ExportOptions = Field(default_factory=ExportOptions)


class DiagramSlideRequest(BaseModel):
    title: str = Field(..., max_length=180)
    account_name: str = Field(default="Account", max_length=180)
    caption: str = Field(default="", max_length=260)
    diagram_url: Optional[str] = Field(default=None, max_length=800)
    diagram_svg: Optional[str] = Field(default=None, max_length=500_000)
    diagram_image_url: Optional[str] = Field(default=None, max_length=800)
    notes: str = Field(default="", max_length=1000)
    options: ExportOptions = Field(default_factory=ExportOptions)


def slugify(value: str, fallback: str = "export") -> str:
    slug = re.sub(r"[^a-z0-9]+", "-", value.lower()).strip("-")
    return slug[:80] or fallback


def timestamp() -> str:
    return time.strftime("%Y%m%dT%H%M%SZ", time.gmtime())


def public_url(path: str) -> str:
    if APP_BASE_URL:
        return f"{APP_BASE_URL.rstrip('/')}{path}"
    return path


def safe_filename(filename: str) -> bool:
    return bool(re.fullmatch(r"[A-Za-z0-9_.-]+\.(pptx|json)$", filename))


def account_name_from_content(content: dict[str, Any]) -> str:
    target = content.get("target_account") or {}
    return target.get("name") or content.get("account_name") or content.get("_meta", {}).get("target_input") or "Account"


def normalize_use_case_deck(request: UseCaseSlideRequest) -> dict[str, Any]:
    return {
        "target_account": {
            "name": request.account_name,
            "sector": request.account_sector,
            "summary": request.use_case.get("account_trigger") or request.use_case.get("problem") or "",
            "sales_thesis": request.use_case.get("business_value") or request.use_case.get("solution") or "",
        },
        "account_signals": [],
        "research_evidence": [],
        "recommended_use_cases": [request.use_case],
        "buyer_map": [],
        "outreach": {
            "opening_angle": request.use_case.get("conversation_starter") or request.use_case.get("business_value") or "",
            "email_subjects": [],
            "first_call_agenda": request.use_case.get("discovery_questions") or [],
        },
        "_meta": {
            "export_type": "use_case_slide",
            "target_input": request.account_name,
        },
    }


def normalize_diagram_deck(request: DiagramSlideRequest) -> dict[str, Any]:
    diagram = {
        "diagram_url": request.diagram_url,
        "diagram_image_url": request.diagram_image_url,
        "has_inline_svg": bool(request.diagram_svg),
    }
    use_case = {
        "title": request.title,
        "priority": "reference",
        "confidence": "high",
        "problem": request.caption or "Reusable architecture diagram export.",
        "account_trigger": request.notes or request.caption,
        "business_value": request.caption or "Use this slide as a partner-facing visual aid.",
        "solution": request.notes,
        "opswat_products": [],
        "discovery_questions": [],
        "diagram": diagram,
    }
    return {
        "target_account": {
            "name": request.account_name,
            "sector": "Diagram export",
            "summary": request.caption,
            "sales_thesis": request.notes,
        },
        "account_signals": [],
        "research_evidence": [],
        "recommended_use_cases": [use_case],
        "buyer_map": [],
        "outreach": {
            "opening_angle": request.caption,
            "email_subjects": [],
            "first_call_agenda": [],
        },
        "_meta": {
            "export_type": "diagram_slide",
            "target_input": request.account_name,
        },
    }


def write_json(path: Path, data: dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")


def run_deck_export(content: dict[str, Any], export_type: str, options: ExportOptions) -> dict[str, Any]:
    if not NODE_BIN.exists() and not shutil.which(str(NODE_BIN)):
        raise RuntimeError(f"Node runtime not found: {NODE_BIN}")
    if not TEMPLATE_PPTX.exists():
        raise RuntimeError(f"Presentation template not found: {TEMPLATE_PPTX}")
    if not DECK_SCRIPT.exists():
        raise RuntimeError(f"Deck export script not found: {DECK_SCRIPT}")

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    WORK_DIR.mkdir(parents=True, exist_ok=True)

    account_name = account_name_from_content(content)
    prefix = options.filename_prefix or f"{slugify(account_name)}-{export_type}"
    export_id = f"{slugify(prefix)}-{timestamp()}-{uuid4().hex[:8]}"
    input_path = WORK_DIR / f"{export_id}.json"
    output_path = OUTPUT_DIR / f"{export_id}.pptx"
    metadata_path = OUTPUT_DIR / f"{export_id}.json"

    write_json(input_path, content)

    env = os.environ.copy()
    if ARTIFACT_TOOL_MODULE:
        env["ARTIFACT_TOOL_MODULE"] = ARTIFACT_TOOL_MODULE

    command = [
        str(NODE_BIN),
        str(DECK_SCRIPT),
        "--input",
        str(input_path),
        "--output",
        str(output_path),
        "--template",
        str(TEMPLATE_PPTX),
    ]
    completed = subprocess.run(command, capture_output=True, text=True, check=False, env=env)
    if completed.returncode != 0:
        raise RuntimeError(completed.stderr.strip() or completed.stdout.strip() or "Deck export failed")

    metadata = {
        "export_id": export_id,
        "export_type": export_type,
        "status": "complete",
        "format": options.format,
        "template": options.template,
        "account_name": account_name,
        "file_name": output_path.name,
        "file_url": public_url(f"/api/files/{output_path.name}"),
        "metadata_url": public_url(f"/api/exports/{metadata_path.name}"),
        "created_at": timestamp(),
    }
    write_json(metadata_path, metadata)
    return metadata


@app.get("/")
def root() -> dict[str, Any]:
    return {
        "name": "OPSWAT Export API",
        "docs": "/docs",
        "health": "/api/health",
    }


@app.get("/api/health")
def health() -> dict[str, Any]:
    return {
        "ok": True,
        "node_bin": str(NODE_BIN),
        "node_exists": NODE_BIN.exists() or bool(shutil.which(str(NODE_BIN))),
        "deck_script": str(DECK_SCRIPT),
        "deck_script_exists": DECK_SCRIPT.exists(),
        "template": str(TEMPLATE_PPTX),
        "template_exists": TEMPLATE_PPTX.exists(),
        "artifact_tool_module_configured": bool(ARTIFACT_TOOL_MODULE),
        "outputs": str(OUTPUT_DIR),
    }


@app.get("/api/capabilities")
def capabilities() -> dict[str, Any]:
    return {
        "formats": ["pptx"],
        "templates": ["opswat-corporate"],
        "exports": [
            "account-map-deck",
            "use-case-slide",
            "diagram-slide",
        ],
        "notes": [
            "The service renders structured content only; it does not perform account research or AI generation.",
            "Diagram-slide v1 packages diagram metadata into a branded slide deck. Direct image placement can be added as the next renderer improvement.",
        ],
    }


@app.post("/api/exports/account-map-deck")
async def export_account_map_deck(payload: AccountMapDeckRequest = Body(...)) -> dict[str, Any]:
    try:
        return await run_in_threadpool(run_deck_export, payload.content, "account-map-deck", payload.options)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.post("/api/exports/use-case-slide")
async def export_use_case_slide(payload: UseCaseSlideRequest = Body(...)) -> dict[str, Any]:
    try:
        content = normalize_use_case_deck(payload)
        return await run_in_threadpool(run_deck_export, content, "use-case-slide", payload.options)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.post("/api/exports/diagram-slide")
async def export_diagram_slide(payload: DiagramSlideRequest = Body(...)) -> dict[str, Any]:
    try:
        content = normalize_diagram_deck(payload)
        return await run_in_threadpool(run_deck_export, content, "diagram-slide", payload.options)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.get("/api/exports/{filename}")
def get_export_metadata(filename: str) -> FileResponse:
    if not safe_filename(filename) or not filename.endswith(".json"):
        raise HTTPException(status_code=404, detail="Export metadata not found")
    path = OUTPUT_DIR / filename
    if not path.exists():
        raise HTTPException(status_code=404, detail="Export metadata not found")
    return FileResponse(path, media_type="application/json", filename=filename)


@app.get("/api/files/{filename}")
def get_export_file(filename: str) -> FileResponse:
    if not safe_filename(filename) or not filename.endswith(".pptx"):
        raise HTTPException(status_code=404, detail="Export file not found")
    path = OUTPUT_DIR / filename
    if not path.exists():
        raise HTTPException(status_code=404, detail="Export file not found")
    return FileResponse(
        path,
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        filename=filename,
    )
