"""EDA router — local data profiling (no LLM) that feeds context into SAP rule generation."""

from __future__ import annotations

import logging
import re
from datetime import datetime
from urllib.parse import quote

from fastapi import APIRouter, File, Form, HTTPException, UploadFile
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import JSONResponse, Response

from app.config import MAX_UPLOAD_BYTES
from app.routers.rules import _extract_excel_metadata, _resolve_project
from app.services import eda_store
from app.services.eda_service import (
    PROMPT_CHAR_LIMIT,
    duplicate_combinations,
    profile_file,
    prompt_header,
    sheet_prompt_block,
)
from app.utils.eda_report_excel import build_quality_workbook

logger = logging.getLogger(__name__)

router = APIRouter(prefix="/eda", tags=["EDA"])


def _run_profile(content: bytes, filename: str) -> dict:
    meta = _extract_excel_metadata(content) if filename.lower().endswith(".xlsx") else {}
    return profile_file(content, filename, meta)


@router.post("/profile")
async def profile_upload(file: UploadFile = File(...), project_id: str = Form("")) -> JSONResponse:
    """Profile every sheet/column of an uploaded Excel or CSV file and save it to the project's history."""
    project = _resolve_project(project_id)
    filename = file.filename or ""
    if not filename.lower().endswith((".xlsx", ".xls", ".csv")):
        raise HTTPException(400, "Unsupported file format. Upload CSV or Excel (.xlsx/.xls).")
    content = await file.read()
    if len(content) > MAX_UPLOAD_BYTES:
        raise HTTPException(413, f"File exceeds {MAX_UPLOAD_BYTES // (1024 * 1024)} MB limit.")

    try:
        profile = await run_in_threadpool(_run_profile, content, filename)
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from exc
    except Exception as exc:
        logger.exception("Profiling failed for %s", filename)
        raise HTTPException(400, f"Could not read file: {exc}") from exc

    prompt = {
        "header": prompt_header(profile),
        "sheets": {s["name"]: sheet_prompt_block(s) for s in profile["sheets"]},
        "char_limit": PROMPT_CHAR_LIMIT,
    }
    saved = eda_store.save_profile(project["project_id"], len(content), profile, prompt)
    return JSONResponse({"status": "success", "data": profile, "prompt": prompt, "history": saved})


@router.post("/duplicate-check")
async def check_duplicate_combinations(
    file: UploadFile = File(...),
    sheet: str = Form(...),
    fields: list[str] = Form(...),
) -> JSONResponse:
    """Check duplicates using a user-selected composite key."""
    filename = file.filename or ""
    if not filename.lower().endswith((".xlsx", ".xls", ".csv")):
        raise HTTPException(400, "Unsupported file format. Upload CSV or Excel (.xlsx/.xls).")
    content = await file.read()
    if len(content) > MAX_UPLOAD_BYTES:
        raise HTTPException(413, f"File exceeds {MAX_UPLOAD_BYTES // (1024 * 1024)} MB limit.")

    try:
        result = await run_in_threadpool(
            duplicate_combinations, content, filename, sheet, fields,
        )
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from exc
    except Exception as exc:
        logger.exception("Duplicate check failed for %s, sheet %s", filename, sheet)
        raise HTTPException(400, f"Could not check duplicates: {exc}") from exc
    return JSONResponse({"status": "success", "data": result})


@router.get("/history")
async def list_history(project_id: str = "") -> JSONResponse:
    project = _resolve_project(project_id)
    return JSONResponse({"status": "success", "data": eda_store.list_profiles(project["project_id"])})


@router.get("/history/{profile_id}")
async def get_history_item(profile_id: str, project_id: str = "") -> JSONResponse:
    project = _resolve_project(project_id)
    item = eda_store.get_profile(profile_id, project["project_id"])
    if not item:
        raise HTTPException(404, "Profile not found in this project.")
    profile, prompt = item.pop("profile"), item.pop("prompt")
    return JSONResponse({"status": "success", "data": profile, "prompt": prompt, "history": item})


@router.get("/history/{profile_id}/report")
async def download_quality_report(profile_id: str, project_id: str = "") -> Response:
    """Excel normalization & anomaly report for a saved profile."""
    project = _resolve_project(project_id)
    item = eda_store.get_profile(profile_id, project["project_id"])
    if not item:
        raise HTTPException(404, "Profile not found in this project.")
    profile = item["profile"]
    if "quality" not in profile:
        raise HTTPException(409, "This profile was created before the normalization report existed — re-run profiling.")
    content = await run_in_threadpool(build_quality_workbook, profile)
    stem = re.sub(r"[^A-Za-z0-9_-]+", "_", profile["filename"].rsplit(".", 1)[0]).strip("_") or "data"
    filename = f"Normalization_Report_{stem}_{datetime.now():%Y%m%d}.xlsx"
    return Response(
        content=content,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename=\"{filename}\"; filename*=UTF-8''{quote(filename)}"},
    )


@router.delete("/history/{profile_id}")
async def delete_history_item(profile_id: str, project_id: str = "") -> JSONResponse:
    project = _resolve_project(project_id)
    if not eda_store.delete_profile(profile_id, project["project_id"]):
        raise HTTPException(404, "Profile not found in this project.")
    return JSONResponse({"status": "success", "message": "Profile removed from history."})
