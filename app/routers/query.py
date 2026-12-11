"""Query router — accepts a question, runs comparison, returns JSON + optional Excel."""

from __future__ import annotations

import json
import logging
import math
import threading
import time
import uuid
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timezone
from pathlib import Path

from fastapi import APIRouter, HTTPException, Query
from fastapi.responses import JSONResponse

from app.config import DEFAULT_PAGE_SIZE, OUTPUT_DIR
from app.models.schemas import (
    ErrorResponse,
    PaginationInfo,
    QueryRequest,
    QueryResponse,
    SheetResult,
)
from app.services.comparison import compare_files
from app.services.error_recovery import build_error_response, execute_with_retry
from app.services.llm_service import parse_question
from app.services.storage import get_metadata, resolve_file_path
from app.utils.excel_writer import write_results_to_excel

logger = logging.getLogger(__name__)

router = APIRouter(prefix="/query", tags=["Query"])

RESULTS_DIR = OUTPUT_DIR / "results"
RESULTS_DIR.mkdir(parents=True, exist_ok=True)
JOBS_DIR = OUTPUT_DIR / "jobs"
JOBS_DIR.mkdir(parents=True, exist_ok=True)

# Comparisons run here, independent of the browser request — navigating away does not cancel them
_job_executor = ThreadPoolExecutor(max_workers=2, thread_name_prefix="compare-job")
_active_jobs: set[str] = set()
_jobs_lock = threading.Lock()


def _save_full_results(result_id: str, sheet_results: dict, output_file: str | None, summary: bool):
    """Persist full (un-paginated) results to a JSON file for later page retrieval."""
    payload = {
        "result_id": result_id,
        "summary": summary,
        "output_file": output_file,
        "sheets": {
            sn: {"records": sr.records, "stats": sr.stats.model_dump()}
            for sn, sr in sheet_results.items()
        },
    }
    path = RESULTS_DIR / f"{result_id}.json"
    path.write_text(json.dumps(payload, default=str), encoding="utf-8")
    return path


def _load_full_results(result_id: str) -> dict | None:
    """Load previously stored full results by result_id."""
    path = RESULTS_DIR / f"{result_id}.json"
    if not path.exists():
        return None
    return json.loads(path.read_text(encoding="utf-8"))


def _paginate_sheets(sheets_data: dict, page: int, page_size: int):
    """Return a paginated slice of records across all sheets and pagination info."""
    paginated_sheets: dict[str, SheetResult] = {}
    total_records = 0

    for sn, sheet in sheets_data.items():
        records = sheet["records"] if isinstance(sheet, dict) else sheet.records
        stats_raw = sheet["stats"] if isinstance(sheet, dict) else sheet.stats.model_dump()
        total_records += stats_raw.get("total", len(records)) if isinstance(stats_raw, dict) else stats_raw.total

        start = (page - 1) * page_size
        end = start + page_size
        page_records = records[start:end]

        from app.models.schemas import SheetStats
        paginated_sheets[sn] = SheetResult(
            records=page_records,
            stats=SheetStats(**stats_raw) if isinstance(stats_raw, dict) else stats_raw,
        )

    # Determine total_pages from the sheet with the most records
    max_records = max(
        (len(s["records"]) if isinstance(s, dict) else len(s.records))
        for s in sheets_data.values()
    ) if sheets_data else 0
    total_pages = max(1, math.ceil(max_records / page_size))

    pagination = PaginationInfo(
        page=page,
        page_size=page_size,
        total_pages=total_pages,
        has_next=page < total_pages,
        has_prev=page > 1,
    )
    return paginated_sheets, total_records, pagination


def _run_comparison(req: QueryRequest):
    """Inner function executed inside the retry loop."""
    if len(req.file_ids) != 2:
        raise ValueError("Exactly 2 file_ids are required for comparison (preload & postload).")

    pre_id, post_id = req.file_ids
    pre_meta = get_metadata(pre_id)
    post_meta = get_metadata(post_id)
    if pre_meta is None or post_meta is None:
        missing = pre_id if pre_meta is None else post_id
        raise FileNotFoundError(f"File '{missing}' not found in metadata store.")

    pre_path = resolve_file_path(pre_id)
    post_path = resolve_file_path(post_id)
    if pre_path is None or post_path is None:
        raise FileNotFoundError("One or both uploaded files are missing from disk.")

    # ── LLM + comparison: fire LLM call async so it runs while files are read ──
    pre_dump = pre_meta.model_dump()
    post_dump = post_meta.model_dump()

    with ThreadPoolExecutor(max_workers=1) as pool:
        llm_future = pool.submit(parse_question, req.question, pre_dump, post_dump)

        # compare_files will start reading Excel while LLM is still in-flight
        # We need llm_params first though, so wait for it before compare_files
        llm_params = llm_future.result()

    logger.info("LLM-derived params: %s", llm_params)

    # Override summary flag if LLM detected it from the question
    summary = req.summary or llm_params.get("summary_mode", False)

    sheet_results, sheet_dfs = compare_files(
        pre_path, post_path,
        pre_dump, post_dump,
        summary_mode=summary,
        primary_keys=llm_params.get("primary_keys"),
        compare_columns=llm_params.get("compare_columns"),
    )

    # Determine if result is tabular (has dataframe rows)
    is_tabular = any(len(df) > 0 for df in sheet_dfs.values())

    output_file = None
    result_id = uuid.uuid4().hex[:12]

    if is_tabular and sheet_dfs:
        # Write full Excel report
        summary_stats = {
            sn: sr.stats.model_dump() for sn, sr in sheet_results.items()
        }
        out_path = write_results_to_excel(
            sheet_dfs,
            summary_stats=summary_stats if req.summary else None,
        )
        output_file = str(out_path.relative_to(OUTPUT_DIR.parent.parent))

        # Store full results JSON for pagination
        _save_full_results(result_id, sheet_results, output_file, req.summary)

    total_records = sum(sr.stats.total for sr in sheet_results.values())

    # Paginate response
    page = max(1, req.page)
    page_size = max(1, min(req.page_size, 500))
    paginated_sheets, _, pagination = _paginate_sheets(
        {sn: sr for sn, sr in sheet_results.items()},
        page, page_size,
    )

    return QueryResponse(
        status="success",
        result_id=result_id if is_tabular else None,
        truncated=pagination.has_next,
        total_records=total_records,
        summary=req.summary,
        pagination=pagination,
        sheets=paginated_sheets,
        output_file=output_file,
    )


def _json_safe(value):
    """Replace NaN/Infinity (from outer merges) with None so the payload is strict JSON."""
    if isinstance(value, float) and not math.isfinite(value):
        return None
    if isinstance(value, dict):
        return {k: _json_safe(v) for k, v in value.items()}
    if isinstance(value, list):
        return [_json_safe(v) for v in value]
    return value


def _execute_query(req: QueryRequest) -> tuple[bool, dict]:
    """Run the comparison with retries; return (success, response payload)."""
    t0 = time.perf_counter()
    success, result, history = execute_with_retry(_run_comparison, req)
    elapsed = round(time.perf_counter() - t0, 2)

    if success:
        resp: QueryResponse = result
        resp.duration_seconds = elapsed
        if len(history) > 1:
            resp.recovery = {
                "attempts_needed": len(history),
                "fixes_applied": [h.fix_applied for h in history if h.fix_applied],
            }
        return True, _json_safe(resp.model_dump(mode="json"))
    return False, _json_safe(build_error_response(history).model_dump(mode="json"))


@router.post("/", response_model=QueryResponse | ErrorResponse)
async def query_data(req: QueryRequest):
    """Run a data comparison/query synchronously (kept for API clients; the UI uses /query/jobs)."""
    success, payload = _execute_query(req)
    return payload if success else JSONResponse(status_code=500, content=payload)


# ── Background jobs ───────────────────────────────────────────────────────────────────

_JOB_SUMMARY_KEYS = ("job_id", "status", "question", "file_ids", "file_names", "summary",
                     "created_at", "started_at", "finished_at", "duration_seconds", "total_records", "error_message")


def _now() -> str:
    return datetime.now(timezone.utc).isoformat()


def _job_path(job_id: str) -> Path:
    return JOBS_DIR / f"{job_id}.json"


def _write_job(job: dict) -> None:
    path = _job_path(job["job_id"])
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(job, default=str), encoding="utf-8")
    tmp.replace(path)


def _read_job(job_id: str) -> dict | None:
    if not job_id.isalnum():
        return None
    path = _job_path(job_id)
    if not path.exists():
        return None
    job = json.loads(path.read_text(encoding="utf-8"))
    with _jobs_lock:
        orphaned = job["status"] in ("queued", "running") and job_id not in _active_jobs
    if orphaned:
        job.update(status="failed", finished_at=_now(),
                   error_message="Interrupted — the server restarted while this comparison was running.")
        _write_job(job)
    return job


def _run_job(job_id: str, req: QueryRequest) -> None:
    job = json.loads(_job_path(job_id).read_text(encoding="utf-8"))
    job.update(status="running", started_at=_now())
    _write_job(job)
    t0 = time.perf_counter()
    try:
        success, payload = _execute_query(req)
    except Exception as exc:
        logger.exception("Background job %s crashed", job_id)
        success, payload = False, {"status": "error", "root_cause": str(exc)}
    job.update(finished_at=_now(), duration_seconds=round(time.perf_counter() - t0, 2))
    if success:
        job.update(status="succeeded", result=payload, total_records=payload.get("total_records", 0))
    else:
        job.update(status="failed", error=payload,
                   error_message=payload.get("root_cause") or payload.get("suggestion") or "Comparison failed.")
    _write_job(job)
    with _jobs_lock:
        _active_jobs.discard(job_id)


@router.post("/jobs", status_code=202)
async def start_job(req: QueryRequest) -> JSONResponse:
    """Start a comparison in the background and return immediately with a job id."""
    if len(req.file_ids) != 2:
        raise HTTPException(400, "Select exactly 2 files (preload & postload).")
    metas = [get_metadata(fid) for fid in req.file_ids]
    if any(m is None for m in metas):
        raise HTTPException(404, "One or both selected files no longer exist.")

    job = {
        "job_id": uuid.uuid4().hex[:12],
        "status": "queued",
        "question": req.question,
        "file_ids": req.file_ids,
        "file_names": [m.original_filename for m in metas],
        "summary": req.summary,
        "page_size": req.page_size,
        "created_at": _now(),
    }
    _write_job(job)
    with _jobs_lock:
        _active_jobs.add(job["job_id"])
    _job_executor.submit(_run_job, job["job_id"], req)
    return JSONResponse({k: job.get(k) for k in _JOB_SUMMARY_KEYS}, status_code=202)


@router.get("/jobs")
async def list_jobs(limit: int = Query(20, ge=1, le=100)) -> JSONResponse:
    """Recent comparison runs, newest first (without result payloads)."""
    paths = sorted(JOBS_DIR.glob("*.json"), key=lambda p: p.stat().st_mtime, reverse=True)[:limit]
    jobs = [j for j in (_read_job(p.stem) for p in paths) if j]
    jobs.sort(key=lambda j: j.get("created_at", ""), reverse=True)
    return JSONResponse({"status": "success", "data": [{k: j.get(k) for k in _JOB_SUMMARY_KEYS} for j in jobs]})


@router.get("/jobs/{job_id}")
async def get_job(job_id: str) -> JSONResponse:
    """Job status; includes the first result page once finished."""
    job = _read_job(job_id)
    if job is None:
        raise HTTPException(404, "Job not found.")
    return JSONResponse(job)


@router.delete("/jobs/{job_id}")
async def delete_job(job_id: str) -> JSONResponse:
    job = _read_job(job_id)
    if job is None:
        raise HTTPException(404, "Job not found.")
    if job["status"] in ("queued", "running"):
        raise HTTPException(409, "This comparison is still running.")
    _job_path(job_id).unlink(missing_ok=True)
    return JSONResponse({"status": "success", "message": "Run removed from history."})


@router.get("/results/{result_id}", response_model=QueryResponse)
async def get_result_page(
    result_id: str,
    page: int = Query(1, ge=1, description="Page number (1-based)"),
    page_size: int = Query(DEFAULT_PAGE_SIZE, ge=1, le=500, description="Records per page per sheet"),
):
    """Fetch a specific page of a previously stored comparison result."""
    stored = _load_full_results(result_id)
    if stored is None:
        raise HTTPException(status_code=404, detail="Result not found. It may have expired or the ID is invalid.")

    paginated_sheets, total_records, pagination = _paginate_sheets(
        stored["sheets"], page, page_size,
    )

    return QueryResponse(
        status="success",
        result_id=result_id,
        truncated=pagination.has_next,
        total_records=total_records,
        summary=stored.get("summary", False),
        pagination=pagination,
        sheets=paginated_sheets,
        output_file=stored.get("output_file"),
    )
