"""EDA router — local data profiling (no LLM) that feeds context into SAP rule generation."""

from __future__ import annotations

import hashlib
import json
import logging
import re
from concurrent.futures import ThreadPoolExecutor, TimeoutError as FuturesTimeout
from datetime import datetime
from urllib.parse import quote

from fastapi import APIRouter, BackgroundTasks, File, Form, HTTPException, Query, Request, UploadFile
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import JSONResponse, Response

from app.config import MAX_UPLOAD_BYTES
from app.routers.rules import _extract_excel_metadata, _resolve_project
from app.services import (
    ai, config_tables, eda_store, field_meanings, frame_cache, normalize, precheck_service, precheck_store, progress,
)
from app.services.eda_service import (
    PROMPT_CHAR_LIMIT,
    READ_SECONDS_PER_MB,
    _read_frames,
    duplicate_combinations,
    load_frames,
    profile_file,
    prompt_header,
    sheet_prompt_block,
)
from app.services.rules_service import RulesService
from app.utils.eda_report_excel import build_quality_workbook
from app.utils.precheck_report_excel import MAX_ROWS_PER_CHECK, build_records_workbook

logger = logging.getLogger(__name__)

router = APIRouter(prefix="/eda", tags=["EDA"])

_REPORT_VERSION = "3"  # raise when the report layout changes, so saved reports are rebuilt


def _excel_response(content: bytes, filename: str) -> Response:
    return Response(
        content=content,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename=\"{filename}\"; filename*=UTF-8''{quote(filename)}"},
    )


def _prompt(profile: dict) -> dict:
    """Text for rule generation; built on request, so older profiles get the current wording too."""
    return {
        "header": prompt_header(profile),
        "sheets": {s["name"]: sheet_prompt_block(s) for s in profile["sheets"]},
        "char_limit": PROMPT_CHAR_LIMIT,
    }


_SAVE_FROM = 0.97            # share of the progress bar before the file is saved
_SAVE_SECONDS_PER_MB = 0.07


def _run_profile(content: bytes, filename: str) -> dict:
    meta = _extract_excel_metadata(content) if filename.lower().endswith(".xlsx") else {}
    with progress.part(0, _SAVE_FROM):
        return profile_file(content, filename, meta)


@router.post("/profile")
async def profile_upload(
    background: BackgroundTasks,
    file: UploadFile = File(...), project_id: str = Form(""), job: str = Form("", max_length=64),
) -> JSONResponse:
    """Profile every sheet/column of an uploaded Excel or CSV file and save it to the project's history.

    `job` is an id chosen by the page, which can then follow the work at /eda/progress/{job}.
    """
    with progress.track(job):
        response = await _profile_upload(file, project_id)
    # every column of the file goes into the field meanings table; unknown ones are looked up after the answer
    profile = json.loads(response.body)["data"]
    background.add_task(fill_field_meanings, field_meanings.profile_pairs(profile))
    return response


@router.get("/progress/{job}")
async def get_progress(job: str) -> JSONResponse:
    """How far a running profile is; null before it starts and after it ends. `server` changes when the
    server restarts, which ends every running job."""
    return JSONResponse({"status": "success", "data": progress.get(job), "server": progress.SERVER_ID})


async def _profile_upload(file: UploadFile, project_id: str) -> JSONResponse:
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

    prompt = _prompt(profile)
    progress.report(_SAVE_FROM, "Saving the file and results", 1, len(content) / 2**20 * _SAVE_SECONDS_PER_MB)
    saved = await run_in_threadpool(eda_store.save_profile, project["project_id"], content, profile, prompt)
    return JSONResponse({"status": "success", "data": profile, "prompt": prompt, "history": saved})


async def _profile_and_upload(profile_id: str, project_id: str, file: UploadFile | None) -> tuple[dict, bytes]:
    """The profile and, for profiles made before files were kept, the re-uploaded file."""
    project = _resolve_project(project_id)
    item = eda_store.get_profile(profile_id, project["project_id"])
    if not item:
        raise HTTPException(404, "Profile not found in this project.")
    if file is None:
        if not item["file_hash"]:
            raise HTTPException(409, f"Select '{item['filename']}' once more: this profile was made before files were saved.")
        return item, b""
    content = await file.read()
    if len(content) > MAX_UPLOAD_BYTES:
        raise HTTPException(413, f"File exceeds {MAX_UPLOAD_BYTES // (1024 * 1024)} MB limit.")
    # Results are stored with the profile, so they must come from the same file
    if (file.filename or "")[:300] != item["filename"] or len(content) != item["file_size"]:
        raise HTTPException(409, f"This is not the profiled file. Select '{item['filename']}' or profile the new file first.")
    return item, content


def _source_frames(item: dict, content: bytes) -> dict:
    if content:
        if not item["file_hash"]:
            eda_store.attach_file(item["profile_id"], content)
        return load_frames(content, item["filename"])[0]
    return eda_store.stored_frames(item["file_hash"], item["filename"])


@router.post("/history/{profile_id}/duplicate-check")
async def check_duplicate_combinations(
    profile_id: str,
    sheet: str = Form(...),
    fields: list[str] = Form(...),
    project_id: str = Form(""),
    file: UploadFile | None = File(None),
) -> JSONResponse:
    """Check duplicates using a user-selected composite key on the profile's saved file."""
    item, content = await _profile_and_upload(profile_id, project_id, file)

    def check() -> dict:
        return duplicate_combinations(_source_frames(item, content), item["filename"], sheet, fields)

    try:
        result = await run_in_threadpool(check)
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from exc
    return JSONResponse({"status": "success", "data": result})


@router.get("/history")
async def list_history(project_id: str = "") -> JSONResponse:
    project = _resolve_project(project_id)
    return JSONResponse({"status": "success", "data": eda_store.list_profiles(project["project_id"])})


@router.post("/history/{profile_id}/normalize")
async def normalize_profile(
    background: BackgroundTasks,
    profile_id: str,
    project_id: str = Form(""),
    zeros: bool = Form(True),
    keep_zero_columns: str = Form("", max_length=20_000),
    drop_empty_rows: bool = Form(True),
    drop_empty_columns: bool = Form(False),
    job: str = Form("", max_length=64),
) -> JSONResponse:
    """Normalize the saved file of a profile (empty, space-only and zero-only values become blanks), save the result
    as a new file and profile it, so it opens in Data Profiling. The page can follow the work at /eda/progress/{job}."""
    try:
        keep = json.loads(keep_zero_columns) if keep_zero_columns else []
    except ValueError:
        keep = None
    if not (isinstance(keep, list) and all(isinstance(c, str) for c in keep)):
        raise HTTPException(400, "keep_zero_columns must be a JSON list of column names.")
    project = _resolve_project(project_id)
    item = eda_store.get_profile(profile_id, project["project_id"])
    if not item:
        raise HTTPException(404, "Profile not found in this project.")
    if not item["file_hash"]:
        raise HTTPException(409, f"The file of this profile was not kept. Profile '{item['filename']}' again first.")

    def work() -> tuple[dict, list, dict]:
        filename = item["filename"]
        is_csv = filename.lower().endswith(".csv")
        progress.report(0, "Loading the saved file", 0.06, item["file_size"] / 2**20 * 0.06)
        frames, labelled = eda_store.stored_parsed(item["file_hash"], filename)
        progress.report(0.06, "Turning empty and zero-only values into blanks", 0.12,
                        sum(df.size for df in frames.values()) * 2e-8)
        new, report = normalize.normalize_frames(frames, zeros=zeros, keep_zero_columns=keep,
                                                 drop_empty_rows=drop_empty_rows, drop_empty_columns=drop_empty_columns)
        del frames
        labels = (normalize.label_rows(eda_store.stored_content(item["file_hash"]), filename, labelled)
                  if labelled else {})
        stem = filename.rsplit(".", 1)[0]
        out_name = f"{stem}_normalized{'.csv' if is_csv else '.xlsx'}"
        progress.report(0.12, "Writing the normalized file", 0.5, normalize.estimate_seconds(new))
        with progress.part(0.12, 0.5):
            if is_csv:
                content = normalize.to_csv(next(iter(new.values())), labels.get(next(iter(new)), None))
            else:
                content = normalize.to_xlsx(new, labels)
        if len(content) > MAX_UPLOAD_BYTES:
            raise ValueError(f"The normalized file is larger than {MAX_UPLOAD_BYTES // 2**20} MB.")
        # the parsed sheets are known already: profiling then does not read the new file again
        suffix = "." + out_name.rpartition(".")[2]
        frame_cache.cached(content, suffix, lambda: (normalize.reindexed(new, set(labels)), set(labels)))
        del new
        with progress.part(0.5, 1):
            profile = _run_profile(content, out_name)
            prompt = _prompt(profile)
            progress.report(_SAVE_FROM, "Saving the file and results", 1, len(content) / 2**20 * _SAVE_SECONDS_PER_MB)
            saved = eda_store.save_profile(project["project_id"], content, profile, prompt)
        return saved, report, profile

    try:
        with progress.track(job):
            saved, report, profile = await run_in_threadpool(work)
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from exc
    background.add_task(fill_field_meanings, field_meanings.profile_pairs(profile))
    return JSONResponse({"status": "success", "data": {"history": saved, "report": report,
                                                         "source": {"profile_id": profile_id, "filename": item["filename"]}}})


@router.get("/history/{profile_id}/file")
async def download_profile_file(profile_id: str, project_id: str = "") -> Response:
    """The saved file of a profile, e.g. a normalized file."""
    project = _resolve_project(project_id)
    item = eda_store.get_profile(profile_id, project["project_id"])
    if not item:
        raise HTTPException(404, "Profile not found in this project.")
    if not item["file_hash"]:
        raise HTTPException(409, "The file of this profile was not kept.")
    content = await run_in_threadpool(eda_store.stored_content, item["file_hash"])
    name = item["filename"]
    if name.lower().endswith(".csv"):
        return Response(content, media_type="text/csv",
                        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"})
    return _excel_response(content, name)


@router.get("/history/{profile_id}")
async def get_history_item(profile_id: str, project_id: str = "") -> JSONResponse:
    project = _resolve_project(project_id)
    item = eda_store.get_profile(profile_id, project["project_id"])
    if not item:
        raise HTTPException(404, "Profile not found in this project.")
    profile = item.pop("profile")
    item.pop("prompt")
    return JSONResponse({"status": "success", "data": profile, "prompt": _prompt(profile), "history": item})


def _saved_rules(run: dict | None, project_id: str) -> list[dict]:
    """Active saved rules for the SAP Rules sheet, when the run itself did not include SAP rules."""
    if not run or any(r["source"] == "rule" for r in run["results"]):
        return []
    return RulesService().list_rules(project_id=project_id, domain=run["options"].get("domain") or None, is_active=True)


def _report(profile_id: str, project_id: str, profile: dict) -> bytes:
    """Generated once, then served from the database until the checks run again (or the saved rules change)."""
    run = precheck_store.get_run(profile_id, project_id, with_groups=True)
    if run and _await_meanings(run):
        run = precheck_store.get_run(profile_id, project_id, with_groups=True)
    library = _saved_rules(run, project_id)
    rules_state = hashlib.sha1(repr(sorted((r["rule_id"], str(r.get("updated_at"))) for r in library)).encode()).hexdigest()[:12]
    meanings = hashlib.sha1(repr([f.get("meaning") for f in (run or {}).get("summary", {}).get("fields", [])]).encode()).hexdigest()[:8]
    version = f"{_REPORT_VERSION}:{run['run_id'] if run else ''}:{rules_state if library else ''}:{meanings}"
    content = eda_store.get_report(profile_id, version)
    if content is None:
        failing = precheck_store.failing_records(run, MAX_ROWS_PER_CHECK) if run else []
        content = build_quality_workbook(profile, run, failing, library)
        eda_store.save_report(profile_id, version, content)
    return content


@router.get("/history/{profile_id}/report")
async def download_quality_report(request: Request, profile_id: str, project_id: str = "") -> Response:
    """Excel normalization & anomaly report for a saved profile."""
    project = _resolve_project(project_id)
    item = eda_store.get_profile(profile_id, project["project_id"])
    if not item:
        raise HTTPException(404, "Profile not found in this project.")
    profile = item["profile"]
    if "quality" not in profile:
        raise HTTPException(409, "This profile was created before the normalization report existed — re-run profiling.")
    content = await run_in_threadpool(_report, profile_id, project["project_id"], profile)
    stem = re.sub(r"[^A-Za-z0-9_-]+", "_", profile["filename"].rsplit(".", 1)[0]).strip("_") or "data"
    return _excel_response(content, f"Profiling_Report_{stem}_{datetime.now():%Y%m%d}.xlsx")


@router.post("/history/{profile_id}/prechecks")
async def run_prechecks(
    profile_id: str,
    background: BackgroundTasks,
    project_id: str = Form(""),
    material: bool = Form(True),
    sap_rules: bool = Form(True),
    domain: str = Form(""),
    rule_sheets: str = Form("", max_length=20_000),
    rule_status: str = Form("active", pattern="^(active|inactive|all)$"),
    job: str = Form("", max_length=64),
    file: UploadFile | None = File(None),
) -> JSONResponse:
    """Run material pre-checks and the project's active SAP rules on the profile's saved file.

    The page can follow the work at /eda/progress/{job}.
    """
    if not material and not sap_rules:
        raise HTTPException(400, "Select material pre-checks, SAP rules or both.")
    # JSON list of the rule sheets (sheet names in SAP Rules, "" = no sheet) whose rules run; empty = every rule
    try:
        picked = json.loads(rule_sheets) if rule_sheets else None
    except ValueError:
        picked = False
    if picked is not None and not (isinstance(picked, list) and all(isinstance(s, str) for s in picked)):
        raise HTTPException(400, "rule_sheets must be a JSON list of sheet names.")
    item, content = await _profile_and_upload(profile_id, project_id, file)

    def check() -> dict:
        suffix = "." + item["filename"].lower().rpartition(".")[2]
        parsed = bool(item["file_hash"]) and frame_cache.has(item["file_hash"], suffix)
        share, seconds_per_mb = (0.05, 0.06) if parsed else (0.4, READ_SECONDS_PER_MB)
        progress.report(0, "Loading the saved file" if parsed else "Reading the file", share,
                        item["file_size"] / 2**20 * seconds_per_mb)
        frames = _source_frames(item, content)
        references = config_tables.load(item["project_id"])
        with progress.part(share, 1):
            return precheck_service.run(item["project_id"], profile_id, frames, material, sap_rules, domain, references,
                                        picked, rule_status)

    try:
        with progress.track(job):
            run = await run_in_threadpool(check)
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from exc
    _queue_meanings(background, run)
    return JSONResponse({"status": "success", "data": run})


_MEANING_WAIT_SECONDS = 60


def _await_meanings(run: dict) -> bool:
    """Before a report is built, look up meanings of fields never asked about, waiting at most a minute.

    Returns True when the look-up finished (here or in a background task that was already running), so the run is read
    again. If the AI is slower, the report is built with what is stored; its cache key holds the meanings, so the next
    download picks up the rest.
    """
    pairs = [(f["field"], f["sheet"]) for f in run["summary"].get("fields", []) if not f.get("meaning")]
    if not pairs or not field_meanings.missing(c for c, _ in pairs):
        return False
    pool = ThreadPoolExecutor(max_workers=1)
    job = pool.submit(fill_field_meanings, pairs)
    pool.shutdown(wait=False)          # a slow answer finishes in the background and is stored then
    try:
        job.result(timeout=_MEANING_WAIT_SECONDS)
        return True
    except FuturesTimeout:
        logger.info("field meanings still being looked up; report built without some of them")
        return False


def _queue_meanings(background: BackgroundTasks, run: dict | None) -> None:
    """Fields the SAP dictionary does not know get a meaning from the AI once, after the answer is sent."""
    pairs = [(f["field"], f["sheet"]) for f in (run or {}).get("summary", {}).get("fields", []) if not f.get("meaning")]
    if pairs:
        background.add_task(fill_field_meanings, pairs)


def fill_field_meanings(pairs: list[tuple[str, str]]) -> int:
    """Store meanings for fields without one; quiet when no AI is configured or it does not answer."""
    if not pairs:
        return 0
    ask = lambda system, user: ai.complete(system, user, temperature=0.1, max_tokens=8000, json_output=True,
                                           accept=field_meanings.parse)
    try:
        return field_meanings.fill(pairs, ask)
    except Exception as exc:          # a background help: never fails a request
        logger.warning("field meanings not filled: %s", exc)
        return 0


@router.get("/field-meanings")
async def get_field_meanings() -> JSONResponse:
    """Stored meanings of fields the built-in SAP dictionary does not know."""
    rows = await run_in_threadpool(field_meanings.list_all)
    return JSONResponse({"status": "success", "data": [{**r, "updated_at": str(r["updated_at"])} for r in rows]})


@router.put("/field-meanings")
async def put_field_meaning(body: dict) -> JSONResponse:
    """Set a field's meaning by hand; it is kept even when the AI is asked again."""
    column = str(body.get("column") or "").strip()[:200]
    meaning = str(body.get("meaning") or "").strip()[:200]
    if not column:
        raise HTTPException(400, "column is required.")
    row = await run_in_threadpool(field_meanings.set_user_meaning, column, meaning,
                                  str(body.get("table") or ""), str(body.get("technical_name") or ""))
    return JSONResponse({"status": "success", "data": {"column": column, "text": field_meanings.text(row)}})


@router.get("/history/{profile_id}/prechecks")
async def get_prechecks(background: BackgroundTasks, profile_id: str, project_id: str = "") -> JSONResponse:
    """Latest pre-check run of a profile, or null when none was made."""
    project = _resolve_project(project_id)
    run = precheck_store.get_run(profile_id, project["project_id"])
    _queue_meanings(background, run)
    return JSONResponse({"status": "success", "data": run})


def _run_or_404(profile_id: str, project_id: str) -> dict:
    run = precheck_store.get_run(profile_id, _resolve_project(project_id)["project_id"])
    if not run:
        raise HTTPException(404, "No pre-check run found for this profile.")
    return run


@router.get("/history/{profile_id}/prechecks/records")
async def get_precheck_records(
    profile_id: str, check: str, bucket: str = "", project_id: str = "",
    page: int = Query(1, ge=1), page_size: int = Query(50, ge=1, le=500),
) -> JSONResponse:
    """Source rows behind one check (or one count bucket of a check)."""
    run = _run_or_404(profile_id, project_id)
    rows, total = precheck_store.records(run, check, bucket, page_size, (page - 1) * page_size)
    return JSONResponse({"status": "success", "data": rows, "total": total, "page": page, "page_size": page_size})


@router.get("/history/{profile_id}/prechecks/records/export")
async def export_precheck_records(
    profile_id: str, check: str, bucket: str = "", project_id: str = "",
) -> Response:
    """All source rows behind one check as Excel."""
    run = _run_or_404(profile_id, project_id)
    result = next((r for r in run["results"] if r["key"] == check), None)
    if not result:
        raise HTTPException(404, "Check not found in this run.")
    rows, _ = precheck_store.records(run, check, bucket)
    content = await run_in_threadpool(build_records_workbook, result, bucket, rows)
    name = re.sub(r"[^A-Za-z0-9_-]+", "_", f"{result['id']}_{bucket}").strip("_")
    return _excel_response(content, f"Records_{name}_{datetime.now():%Y%m%d}.xlsx")


# ── Config tables (T134, T006 …) of a project, used by every check run ─────────
@router.get("/config-tables")
async def list_config_tables(project_id: str = "") -> JSONResponse:
    project = _resolve_project(project_id)
    return JSONResponse({"status": "success", "data": await run_in_threadpool(config_tables.list_tables, project["project_id"])})


@router.post("/config-tables")
async def upload_config_tables(
    file: UploadFile = File(...), project_id: str = Form(""), name: str = Form("", max_length=60),
) -> JSONResponse:
    """Store the tables of an Excel or CSV file: one per sheet, or the given name for a single table."""
    project = _resolve_project(project_id)
    filename = (file.filename or "config.xlsx")[:200]
    content = await file.read()
    if len(content) > MAX_UPLOAD_BYTES:
        raise HTTPException(413, f"File exceeds {MAX_UPLOAD_BYTES // (1024 * 1024)} MB limit.")

    def store() -> list[dict]:
        frames, _ = _read_frames(content, filename)
        return config_tables.save_upload(project["project_id"], frames, filename, name)

    try:
        saved = await run_in_threadpool(store)
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from exc
    except Exception as exc:
        logger.exception("Config table upload failed for %s", filename)
        raise HTTPException(400, f"Could not read file: {exc}") from exc
    return JSONResponse({"status": "success", "data": saved})


@router.delete("/config-tables/{table_id}")
async def delete_config_table(table_id: str, project_id: str = "") -> JSONResponse:
    project = _resolve_project(project_id)
    if not await run_in_threadpool(config_tables.delete, project["project_id"], table_id):
        raise HTTPException(404, "Config table not found in this project.")
    return JSONResponse({"status": "success"})


@router.delete("/history/{profile_id}")
async def delete_history_item(profile_id: str, project_id: str = "") -> JSONResponse:
    project = _resolve_project(project_id)
    if not eda_store.delete_profile(profile_id, project["project_id"]):
        raise HTTPException(404, "Profile not found in this project.")
    return JSONResponse({"status": "success", "message": "Profile removed from history."})
