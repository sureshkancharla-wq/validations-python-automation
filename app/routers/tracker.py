"""Data trackers of a project: create (from a description and/or an old template, with the LLM), edit, ask the
assistant for changes, answer its questions, undo, export to Excel."""

from __future__ import annotations

import logging
import re
from typing import Any

from fastapi import APIRouter, Body, File, Form, HTTPException, UploadFile
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import JSONResponse, Response

from app.config import MAX_UPLOAD_BYTES
from app.services import ai
from app.services import tracker as tk
from app.services import tracker_excel, tracker_template
from app.services.tracker_store import Conflict
from app.services import tracker_store

logger = logging.getLogger(__name__)
router = APIRouter(prefix="/tracker", tags=["Data tracker"])


def _ok(data: Any = None, **extra: Any) -> JSONResponse:
    return JSONResponse({"status": "success", "data": data, **extra})


def _project_name(project_id: str) -> str:
    try:
        from app.services.rules_service import rules_service
        return (rules_service.get_project(project_id) or {}).get("name", "") if project_id else ""
    except Exception:                        # no database: the name only helps the assistant
        return ""


def _load(tracker_id: str) -> dict[str, Any]:
    if not re.fullmatch(r"[0-9a-f]{12}", tracker_id or ""):
        raise HTTPException(404, "Tracker not found.")
    doc = tracker_store.store.get(tracker_id)
    if doc is None:
        raise HTTPException(404, "Tracker not found.")
    return doc


@router.get("/list")
async def list_trackers(project_id: str = "") -> JSONResponse:
    return _ok(await run_in_threadpool(tracker_store.store.list, project_id),
               ai=bool(ai.configured()), types=tk.TYPE_TEXT)


@router.post("/create")
async def create_tracker(name: str = Form(""), project_id: str = Form(""), purpose: str = Form(""),
                         keep_rows: bool = Form(False), file: UploadFile | None = File(None)) -> JSONResponse:
    template = None
    if file is not None and file.filename:
        content = await file.read()
        if len(content) > MAX_UPLOAD_BYTES:
            raise HTTPException(413, "The template is too large.")
        try:
            template = await run_in_threadpool(tracker_template.read, content, file.filename)
        except ValueError as exc:
            raise HTTPException(400, str(exc))
        except Exception as exc:
            logger.exception("template %s could not be read", file.filename)
            raise HTTPException(400, f"The template could not be read: {exc}")
    if not name.strip():
        name = (re.sub(r"\.[^.]+$", "", file.filename) if template else "") or "Data tracker"
    project = await run_in_threadpool(_project_name, project_id)
    doc, outcome = await run_in_threadpool(tk.create, project_id, project, name, purpose, template, keep_rows)
    doc = await run_in_threadpool(tracker_store.store.save, doc, "created")
    return _ok(doc, outcome=outcome)


@router.get("/{tracker_id}")
async def get_tracker(tracker_id: str) -> JSONResponse:
    return _ok(await run_in_threadpool(_load, tracker_id))


@router.put("/{tracker_id}")
async def save_tracker(tracker_id: str, body: dict = Body(...)) -> JSONResponse:
    """The page saves the whole tracker; `version` is the version it was edited from."""
    current = await run_in_threadpool(_load, tracker_id)
    doc = tk.clean({**body.get("doc", {}), "id": tracker_id, "project_id": current.get("project_id", "")})
    doc["created"] = current.get("created")
    try:
        doc = await run_in_threadpool(tracker_store.store.save, doc, str(body.get("note") or "edited")[:200],
                                      int(body.get("version", current["version"])))
    except Conflict as exc:
        raise HTTPException(409, f"The tracker was changed elsewhere ({exc}). Reload it to see the latest version.")
    return _ok(doc)


@router.post("/{tracker_id}/assistant")
async def ask_assistant(tracker_id: str, body: dict = Body(...)) -> JSONResponse:
    """Answers to the assistant's questions and/or a change asked in words: the assistant changes the tracker."""
    doc = await run_in_threadpool(_load, tracker_id)
    if body.get("version") is not None and int(body["version"]) != doc["version"]:
        raise HTTPException(409, "The tracker changed since you opened it. Reload it, then ask again.")
    answers = {str(k): str(v) for k, v in (body.get("answers") or {}).items()}
    instruction = str(body.get("instruction") or "").strip()[:4000]
    answered = tk.answer_questions(doc, answers)
    if not answered and not instruction:
        raise HTTPException(400, "Answer a question or describe the change you want.")
    project = await run_in_threadpool(_project_name, doc.get("project_id", ""))
    try:
        outcome = await run_in_threadpool(tk.run_ai, doc, project, instruction)
    except ai.AIUnavailable as exc:
        raise HTTPException(503, f"The AI assistant is not available: {exc}")
    try:
        doc = await run_in_threadpool(tracker_store.store.save, doc, "assistant: " + outcome["summary"][:150],
                                      doc["version"])
    except Conflict as exc:
        raise HTTPException(409, f"The tracker was changed elsewhere ({exc}). Reload it, then ask again.")
    return _ok(doc, outcome=outcome)


@router.post("/{tracker_id}/questions/{question_id}/dismiss")
async def dismiss_question(tracker_id: str, question_id: str) -> JSONResponse:
    doc = await run_in_threadpool(_load, tracker_id)
    q = next((q for q in doc.get("questions") or [] if q["id"] == question_id), None)
    if q is None:
        raise HTTPException(404, "Question not found.")
    q["status"], q["answer"] = "done", q.get("answer") or "(skipped)"
    return _ok(await run_in_threadpool(tracker_store.store.save, doc, "question skipped"))


@router.get("/{tracker_id}/versions")
async def list_versions(tracker_id: str) -> JSONResponse:
    await run_in_threadpool(_load, tracker_id)
    return _ok(await run_in_threadpool(tracker_store.store.versions, tracker_id))


@router.post("/{tracker_id}/restore/{version}")
async def restore_version(tracker_id: str, version: int) -> JSONResponse:
    """Bring back an earlier version (as a new version: nothing is lost)."""
    current = await run_in_threadpool(_load, tracker_id)
    old = await run_in_threadpool(tracker_store.store.version, tracker_id, version)
    if old is None:
        raise HTTPException(404, "That version is no longer kept.")
    tk.log(old, "user", f"Restored version {version}")
    old["version"] = current["version"]
    return _ok(await run_in_threadpool(tracker_store.store.save, old, f"restored version {version}"))


@router.delete("/{tracker_id}")
async def delete_tracker(tracker_id: str) -> JSONResponse:
    await run_in_threadpool(_load, tracker_id)
    await run_in_threadpool(tracker_store.store.delete, tracker_id)
    return _ok()


@router.get("/{tracker_id}/excel")
async def export_excel(tracker_id: str) -> Response:
    doc = await run_in_threadpool(_load, tracker_id)
    project = await run_in_threadpool(_project_name, doc.get("project_id", ""))
    content = await run_in_threadpool(tracker_excel.build, doc, project)
    name = re.sub(r"[^\w\- ]", "_", doc["name"]).strip() or "tracker"
    return Response(content, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f'attachment; filename="{name}.xlsx"'})
