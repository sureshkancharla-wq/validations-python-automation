"""Excel → PostgreSQL router — sheet/column mappings, SQL preview and background loads."""

from __future__ import annotations

import logging
import time

from fastapi import APIRouter, File, Form, HTTPException, UploadFile
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import JSONResponse

from app.config import MAX_UPLOAD_BYTES
from app.models.schemas import PgLoadRequest, PgMappingPayload
from app.routers.rules import _resolve_project
from app.services import pgload_service as svc

logger = logging.getLogger(__name__)

router = APIRouter(prefix="/pgload", tags=["Excel to PostgreSQL"])

_UPLOAD_RETENTION_SECONDS = 7 * 24 * 3600


def _cleanup_old_uploads() -> None:
    cutoff = time.time() - _UPLOAD_RETENTION_SECONDS
    for p in svc.PGLOAD_DIR.glob("*"):
        if p.is_file() and p.stat().st_mtime < cutoff:
            p.unlink(missing_ok=True)


def _mapping_or_404(mapping_id: str, project_id: str) -> dict:
    m = svc.get_mapping(mapping_id, project_id)
    if not m:
        raise HTTPException(404, "Mapping not found in this project.")
    return m


@router.post("/upload")
async def upload(file: UploadFile = File(...), project_id: str = Form(""), mapping_id: str = Form("")) -> JSONResponse:
    """Upload an Excel/CSV file; returns sheets/columns with a suggested mapping (or the saved one re-applied)."""
    project = _resolve_project(project_id)
    filename = file.filename or ""
    if not filename.lower().endswith((".xlsx", ".xls", ".csv")):
        raise HTTPException(400, "Upload an .xlsx, .xls or .csv file.")
    content = await file.read()
    if len(content) > MAX_UPLOAD_BYTES:
        raise HTTPException(413, f"File exceeds {MAX_UPLOAD_BYTES // (1024 * 1024)} MB limit.")

    saved = _mapping_or_404(mapping_id, project["project_id"]) if mapping_id else None
    _cleanup_old_uploads()
    token = svc.save_upload(content, filename)
    try:
        analysis = await run_in_threadpool(svc.analyze, svc.upload_path(token))
    except Exception as exc:
        logger.exception("Could not analyze %s", filename)
        raise HTTPException(400, f"Could not read file: {exc}") from exc

    return JSONResponse({
        "status": "success",
        "upload_token": token,
        "filename": filename,
        "sheets": svc.merge_mapping(analysis, saved["sheets"] if saved else None),
        "mapping": {k: v for k, v in saved.items() if k != "sheets"} if saved else None,
    })


@router.get("/mappings")
async def list_mappings(project_id: str = "") -> JSONResponse:
    project = _resolve_project(project_id)
    return JSONResponse({"status": "success", "data": svc.list_mappings(project["project_id"])})


@router.get("/mappings/{mapping_id}")
async def get_mapping(mapping_id: str, project_id: str = "") -> JSONResponse:
    """Saved mapping, re-applied to its last uploaded file when that file is still available."""
    project = _resolve_project(project_id)
    m = _mapping_or_404(mapping_id, project["project_id"])
    path = svc.upload_path(m.get("last_upload_token", ""))
    sheets, token = m["sheets"], ""
    if path:
        try:
            sheets = svc.merge_mapping(await run_in_threadpool(svc.analyze, path), m["sheets"])
            token = m["last_upload_token"]
        except Exception:
            logger.warning("Stored upload for mapping %s is unreadable", mapping_id)
    return JSONResponse({"status": "success", "mapping": {k: v for k, v in m.items() if k != "sheets"},
                         "sheets": sheets, "upload_token": token})


def _check_payload(req: PgMappingPayload) -> None:
    if not req.name.strip():
        raise HTTPException(400, "Mapping name is required.")
    errors = svc.validate(req.target_schema, req.sheets, req.load_mode)
    if errors:
        raise HTTPException(422, {"message": "Mapping is not valid.", "errors": errors})


@router.post("/mappings", status_code=201)
async def create_mapping(req: PgMappingPayload) -> JSONResponse:
    project = _resolve_project(req.project_id)
    _check_payload(req)
    if svc.mapping_name_taken(project["project_id"], req.name.strip()):
        raise HTTPException(409, f"A mapping named '{req.name.strip()}' already exists.")
    m = svc.save_mapping(project["project_id"], req.model_dump() | {"name": req.name.strip()})
    return JSONResponse({"status": "success", "data": {k: v for k, v in m.items() if k != "sheets"}}, status_code=201)


@router.put("/mappings/{mapping_id}")
async def update_mapping(mapping_id: str, req: PgMappingPayload) -> JSONResponse:
    project = _resolve_project(req.project_id)
    _mapping_or_404(mapping_id, project["project_id"])
    _check_payload(req)
    if svc.mapping_name_taken(project["project_id"], req.name.strip(), exclude_id=mapping_id):
        raise HTTPException(409, f"A mapping named '{req.name.strip()}' already exists.")
    m = svc.save_mapping(project["project_id"], req.model_dump() | {"name": req.name.strip()}, mapping_id)
    return JSONResponse({"status": "success", "data": {k: v for k, v in m.items() if k != "sheets"}})


@router.delete("/mappings/{mapping_id}")
async def delete_mapping(mapping_id: str, project_id: str = "") -> JSONResponse:
    project = _resolve_project(project_id)
    if not svc.delete_mapping(mapping_id, project["project_id"]):
        raise HTTPException(404, "Mapping not found in this project.")
    return JSONResponse({"status": "success", "message": "Mapping deleted. Tables already created in PostgreSQL are kept."})


@router.post("/preview")
async def preview(req: PgMappingPayload) -> JSONResponse:
    """Validate the mapping and return the SQL a load would run (nothing is executed)."""
    _resolve_project(req.project_id)
    errors = svc.validate(req.target_schema, req.sheets, req.load_mode)
    if errors:
        return JSONResponse({"status": "invalid", "errors": errors}, status_code=422)
    result = await run_in_threadpool(svc.preview, req.target_schema, req.sheets, req.load_mode)
    return JSONResponse({"status": "success", **result})


@router.post("/loads", status_code=202)
async def start_load(req: PgLoadRequest) -> JSONResponse:
    """Save the mapping (optional) and load the uploaded file into PostgreSQL in the background."""
    project = _resolve_project(req.project_id)
    path = svc.upload_path(req.upload_token)
    if not path:
        raise HTTPException(400, "The uploaded file is no longer available \u2014 upload the Excel again.")
    errors = svc.validate(req.target_schema, req.sheets, req.load_mode)
    if errors:
        raise HTTPException(422, {"message": "Mapping is not valid.", "errors": errors})

    mapping_id = req.mapping_id or None
    if req.save_mapping:
        if not req.name.strip():
            raise HTTPException(400, "Give the mapping a name so it can be re-used for updated files.")
        if mapping_id:
            _mapping_or_404(mapping_id, project["project_id"])
        if svc.mapping_name_taken(project["project_id"], req.name.strip(), exclude_id=mapping_id or ""):
            raise HTTPException(409, f"A mapping named '{req.name.strip()}' already exists.")
        saved = svc.save_mapping(project["project_id"], req.model_dump() | {"name": req.name.strip()}, mapping_id)
        mapping_id = saved["mapping_id"]

    load_id = svc.start_load(project["project_id"], mapping_id, path, req.source_filename,
                             req.target_schema, req.sheets, req.load_mode)
    return JSONResponse({"status": "accepted", "load_id": load_id, "mapping_id": mapping_id}, status_code=202)


@router.get("/loads/{load_id}")
async def get_load(load_id: str, project_id: str = "") -> JSONResponse:
    project = _resolve_project(project_id)
    load = svc.get_load(load_id, project["project_id"])
    if not load:
        raise HTTPException(404, "Load not found.")
    return JSONResponse({"status": "success", "data": load})


@router.get("/mappings/{mapping_id}/loads")
async def mapping_loads(mapping_id: str, project_id: str = "") -> JSONResponse:
    project = _resolve_project(project_id)
    return JSONResponse({"status": "success", "data": svc.list_loads(project["project_id"], mapping_id)})
