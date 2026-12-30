"""Cross-system match: is a record of one system (e.g. IFS) already in another (e.g. ECC)? See cross_match."""

from __future__ import annotations

import logging
import threading
import time
import uuid
from typing import Any

from fastapi import APIRouter, Body, File, HTTPException, Query, UploadFile
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import JSONResponse, Response

from app.config import MAX_UPLOAD_BYTES
from app.services import (
    cross_match, field_meanings, match_checks, match_checks_excel, match_excel, match_reports, progress, word_maps,
)
from app.services.normalize import to_xlsx

logger = logging.getLogger(__name__)
router = APIRouter(prefix="/match", tags=["Cross-system match"])


def _ok(data: Any = None, **extra: Any) -> JSONResponse:
    return JSONResponse({"status": "success", "data": data, "server": progress.SERVER_ID, **extra})


def _meta(cid: str) -> dict[str, Any]:
    try:
        return cross_match.get(cid)
    except KeyError:
        raise HTTPException(404, "Comparison not found") from None


def _side(side: str) -> str:
    if side not in ("a", "b"):
        raise HTTPException(400, "side must be a or b")
    return side


@router.get("/comparisons")
async def list_comparisons(project_id: str = "") -> JSONResponse:
    return _ok(cross_match.list_all(project_id))


@router.post("/comparisons")
async def create_comparison(payload: dict = Body(...)) -> JSONResponse:
    meta = cross_match.create(str(payload.get("name", "")), str(payload.get("label_a", "")),
                              str(payload.get("label_b", "")), str(payload.get("project_id", "")))
    return _ok(meta)


@router.get("/word-maps")
async def get_word_maps() -> JSONResponse:
    """How names and addresses are written alike: built-in mappings and the user's own."""
    return _ok(word_maps.listing())


@router.put("/word-maps")
async def put_word_map(body: dict = Body(...)) -> JSONResponse:
    try:
        word_maps.set_custom(str(body.get("kind", "")), str(body.get("variant", "")), str(body.get("canonical", "")))
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    return _ok(word_maps.listing())


@router.delete("/word-maps")
async def delete_word_map(kind: str = Query(...), variant: str = Query(...)) -> JSONResponse:
    word_maps.remove_custom(kind, variant)
    return _ok(word_maps.listing())


@router.get("/{cid}")
async def get_comparison(cid: str) -> JSONResponse:
    _meta(cid)
    meta = await run_in_threadpool(cross_match.reread_old_files, cid)
    return _ok(meta, rules=cross_match.rules_of(meta), flow=cross_match.flow_of(meta),
               summary=await run_in_threadpool(_summary, cid))


def _summary(cid: str) -> dict[str, Any] | None:
    try:
        return cross_match.summary(cid)
    except Exception:
        logger.exception("Summary of %s failed", cid)
        return None


@router.delete("/{cid}")
async def delete_comparison(cid: str) -> JSONResponse:
    _meta(cid)
    cross_match.delete(cid)
    try:
        await run_in_threadpool(match_reports.delete_for, cid)
    except Exception:
        logger.exception("Deleting stored reports of %s failed", cid)
    return _ok()


@router.post("/{cid}/files/{side}")
async def upload_files(cid: str, side: str, files: list[UploadFile] = File(...)) -> JSONResponse:
    _meta(cid)
    _side(side)
    items = []
    for f in files:
        content = await f.read()
        if len(content) > MAX_UPLOAD_BYTES:
            raise HTTPException(413, f"{f.filename} exceeds {MAX_UPLOAD_BYTES // 2**20} MB.")
        items.append((f.filename or "file", content))
    out = await run_in_threadpool(cross_match.add_files, cid, side, items)
    return _ok(out["meta"], errors=out["errors"])


@router.delete("/{cid}/files/{side}/{fid}")
async def remove_file(cid: str, side: str, fid: str) -> JSONResponse:
    _meta(cid)
    return _ok(cross_match.remove_file(cid, _side(side), fid))


@router.put("/{cid}/setup")
async def save_setup(cid: str, payload: dict = Body(...)) -> JSONResponse:
    """Main tables, joins and id columns of each side; the field map; the score limits; names and labels."""
    meta = _meta(cid)
    for side in ("a", "b"):
        given = (payload.get("sides") or {}).get(side) or {}
        s = meta["sides"][side]
        known = {t["id"] for f in s["files"] for t in f["tables"]}
        if "label" in given:
            s["label"] = str(given["label"]).strip() or s["label"]
        if "main" in given:
            s["main"] = [t for t in given["main"] if t in known]
        if "joins" in given:
            s["joins"] = [{"table": j.get("table"), "left": j.get("left"), "right": j.get("right")}
                          for j in given["joins"] if j.get("table") in known]
        if "id_cols" in given:
            s["id_cols"] = [str(c) for c in given["id_cols"] if c]
    if "name" in payload:
        meta["name"] = str(payload["name"]).strip() or meta["name"]
    if "mapping" in payload:
        mapping = []
        for m in payload["mapping"]:
            if not m.get("a") and not m.get("b"):
                continue                       # a field picked on one side waits there for its partner
            mapping.append({
                "a": str(m.get("a") or ""), "b": str(m.get("b") or ""),
                "method": m.get("method") if m.get("method") in cross_match.METHODS else "text",
                "group": str(m.get("group") or cross_match.pair_group(m)).strip()[:60] or "Other",
                "weight": min(10.0, max(0.0, float(m.get("weight") or 0))), "key": bool(m.get("key")),
            })
        meta["mapping"] = mapping
    if "groups" in payload:
        meta["groups"] = [{"name": str(g.get("name") or "").strip()[:60], "role": "detail" if g.get("role") == "detail" else "record"}
                          for g in payload["groups"] or [] if str(g.get("name") or "").strip()]
    meta["groups"] = cross_match.groups_of(meta)
    if "rules" in payload:
        if payload["rules"] is None:
            meta.pop("rules", None)              # back to the suggested levels
        else:
            meta["rules"] = [{"group": str(r.get("group") or "")[:60], "fields": [str(f) for f in r.get("fields") or []][:12],
                              "effect": r.get("effect") if r.get("effect") in cross_match.EFFECTS
                              else ("same" if r.get("decides") else "info")}
                             for r in payload["rules"] or [] if r.get("fields")][:cross_match.MAX_RULES]
    if "flow" in payload:
        if payload["flow"] is None:
            meta.pop("flow", None)               # back to the suggested flow
        else:
            meta["flow"] = [{"groups": [str(g)[:60] for g in st.get("groups") or []][:10],
                             "mode": st.get("mode") if st.get("mode") in cross_match.STEP_MODES else "score"}
                            for st in payload["flow"] or [] if isinstance(st, dict) and st.get("groups")][:cross_match.MAX_STEPS]
    if "settings" in payload:
        s = payload["settings"] or {}
        match = min(100.0, max(1.0, float(s.get("match", meta["settings"]["match"]))))
        review = min(match, max(0.0, float(s.get("review", meta["settings"]["review"]))))
        flow_score = s.get("flow_score", meta["settings"].get("flow_score", cross_match.DEFAULT_SETTINGS["flow_score"]))
        meta["settings"] = {"match": match, "review": review,
                            "flow_score": flow_score if flow_score in cross_match.FLOW_SCORES else "all"}
    cross_match.save_meta(meta)
    return _ok(meta, rules=cross_match.rules_of(meta), flow=cross_match.flow_of(meta),
               summary=await run_in_threadpool(_summary, cid))


def _columns(cid: str) -> dict[str, Any]:
    meta = cross_match.get(cid)
    out = {}
    for side in ("a", "b"):
        df = cross_match.dataset(cid, meta, side)
        names = {c.rsplit(".", 1)[-1] for c in cross_match.data_columns(df)}
        try:
            meanings = field_meanings.meanings(names)
        except Exception:
            meanings = {}
        out[side] = {"rows": len(df), "columns": cross_match.column_info(df, meanings)}
    return out


@router.get("/{cid}/columns")
async def columns(cid: str) -> JSONResponse:
    """Columns of each side as built from its tables, with how full they are, examples and SAP meanings."""
    _meta(cid)
    try:
        return _ok(await run_in_threadpool(_columns, cid))
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from None


def _join_check(cid: str, side: str, payload: dict[str, Any]) -> dict[str, Any]:
    meta = cross_match.get(cid)
    out = cross_match.join_check(
        cid, meta, side, int(payload.get("k") or 0),
        fields=[str(f) for f in payload.get("fields") or []][:30] or None,
        show=str(payload.get("show") or "all"),
        offset=max(0, int(payload.get("offset") or 0)), limit=min(200, max(1, int(payload.get("limit") or 50))))
    out["all_rows"] = len(cross_match.dataset(cid, meta, side))       # rows of the side after all its joins
    return out


@router.post("/{cid}/join-check/{side}")
async def join_check(cid: str, side: str, payload: dict | None = Body(None)) -> JSONResponse:
    """Is join k of a side right? Main rows found once, several times or not at all, and the joined rows with the
    chosen fields: {"k": 0, "fields": [...], "show": "all|found|several|not_found|no_key", "offset": 0, "limit": 50}."""
    _meta(cid)
    try:
        return _ok(await run_in_threadpool(_join_check, cid, _side(side), payload or {}))
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from None


def _suggest(cid: str, only_a: list[str] | None, only_b: list[str] | None) -> list[dict[str, Any]]:
    meta = cross_match.get(cid)
    return cross_match.suggest_mapping(cross_match.dataset(cid, meta, "a"), cross_match.dataset(cid, meta, "b"),
                                       only_a, only_b)


@router.post("/{cid}/suggest")
async def suggest(cid: str, payload: dict | None = Body(None)) -> JSONResponse:
    """Field pairs that look alike; with {"a": [...], "b": [...]} only among these columns (fields picked to compare)."""
    _meta(cid)
    payload = payload or {}
    only_a = [str(c) for c in payload["a"]] if isinstance(payload.get("a"), list) else None
    only_b = [str(c) for c in payload["b"]] if isinstance(payload.get("b"), list) else None
    return _ok(await run_in_threadpool(_suggest, cid, only_a, only_b))


# ── Matching runs as a server job, like profiling: leaving the page does not stop it ──────────────────────────
_jobs: dict[str, dict[str, Any]] = {}
_jobs_lock = threading.Lock()


def _set_job(job: str, **state: Any) -> None:
    with _jobs_lock:
        _jobs[job] = {**_jobs.get(job, {}), **state, "at": time.monotonic()}
        for old in [k for k, v in _jobs.items() if time.monotonic() - v["at"] > 3600 and v["state"] != "running"]:
            del _jobs[old]


def _match_job(job: str, cid: str) -> None:
    from app.routers.eda import _ordinal, heavy_slot   # one large job at a time, shared with profiling

    def waiting(position: int) -> None:
        _set_job(job, state="queued", position=position)
        progress.report(0, f"Waiting — {_ordinal(position)} in line (large jobs run one at a time)", 0)

    try:
        meta = cross_match.get(cid)
        size = sum(f["size"] for s in meta["sides"].values() for f in s["files"])
        with progress.track(job):
            with heavy_slot(job, size, waiting):
                _set_job(job, state="running", position=0)
                summary = cross_match.run(cid)
    except ValueError as exc:
        _set_job(job, state="failed", error=str(exc))
        return
    except Exception as exc:
        logger.exception("Match %s failed", cid)
        _set_job(job, state="failed", error=f"Matching failed: {exc}")
        return
    _set_job(job, state="done", summary=summary, report={"state": "saving"})
    try:                                           # the results are on the page already; the report follows
        row = _store_report(cid, "Saved when the run ended")
        _set_job(job, report={"state": "saved", **row})
    except Exception as exc:
        logger.exception("Storing the report of %s failed", cid)
        _set_job(job, report={"state": "failed", "error": str(exc)})


def _store_report(cid: str, note: str) -> dict[str, Any]:
    """Build the Excel report of the current results and keep it in the database."""
    meta = cross_match.get(cid)
    summary = cross_match.summary(cid) or {}
    content = match_excel.build(cid)
    return match_reports.save(meta, summary, content, note)


@router.post("/{cid}/run")
async def start_run(cid: str) -> JSONResponse:
    meta = _meta(cid)
    if not any(m.get("a") and m.get("b") for m in meta["mapping"]):
        raise HTTPException(400, "Map at least one field of the two systems first.")
    with _jobs_lock:
        running = next((k for k, v in _jobs.items() if v.get("cid") == cid and v["state"] in ("running", "queued")), None)
    if running:
        return _ok({"job": running})
    job = uuid.uuid4().hex[:16]
    _set_job(job, state="running", cid=cid)
    threading.Thread(target=_match_job, args=(job, cid), name=f"match-{job}", daemon=True).start()
    return _ok({"job": job})


# ── Run checks on the records of the match (by default the new ones), as Run checks in Data profiling ──────────
def _checks_job(job: str, cid: str, options: dict[str, Any]) -> None:
    try:
        with progress.track(job):
            out = match_checks.run_checks(cid, **options)
    except ValueError as exc:
        _set_job(job, state="failed", error=str(exc))
        return
    except Exception as exc:
        logger.exception("Checks of match %s failed", cid)
        _set_job(job, state="failed", error=f"Checks failed: {exc}")
        return
    _set_job(job, state="done", checks=out)


@router.post("/{cid}/checks")
async def start_checks(cid: str, payload: dict | None = Body(None)) -> JSONResponse:
    """{"material": true, "sap_rules": true, "duplicates": true, "domain": "", "rule_status": "active|inactive|all",
    "rule_sheets": [...] or null for all, "outcomes": ["new", ...], "project_id": ""} — runs as a server job."""
    _meta(cid)
    p = payload or {}
    sheets = p.get("rule_sheets")
    if sheets is not None and not (isinstance(sheets, list) and all(isinstance(s, str) for s in sheets)):
        raise HTTPException(400, "rule_sheets must be a list of sheet names.")
    options = {"material": bool(p.get("material", True)), "sap_rules": bool(p.get("sap_rules", True)),
               "duplicates": bool(p.get("duplicates", True)),
               "domain": str(p.get("domain") or ""), "rule_status": str(p.get("rule_status") or "active"),
               "rule_sheets": sheets, "outcomes": [str(o) for o in p.get("outcomes") or match_checks.DEFAULT_OUTCOMES],
               "project_id": str(p.get("project_id") or "")}
    if not options["material"] and not options["sap_rules"] and not options["duplicates"]:
        raise HTTPException(400, "Select material pre-checks, SAP rules or duplicates.")
    with _jobs_lock:
        running = next((k for k, v in _jobs.items() if v.get("checks_cid") == cid and v["state"] == "running"), None)
    if running:
        return _ok({"job": running})
    job = uuid.uuid4().hex[:16]
    _set_job(job, state="running", checks_cid=cid)
    threading.Thread(target=_checks_job, args=(job, cid, options), name=f"match-checks-{job}", daemon=True).start()
    return _ok({"job": job})


@router.get("/{cid}/checks")
async def get_checks(cid: str) -> JSONResponse:
    """The last checks run of the comparison (null when none), marked stale when the match ran again since."""
    _meta(cid)
    return _ok(await run_in_threadpool(match_checks.last, cid))


@router.get("/{cid}/checks/records")
async def check_records(cid: str, check: str, bucket: str = "", offset: int = Query(0, ge=0),
                        limit: int = Query(50, ge=1, le=500)) -> JSONResponse:
    _meta(cid)
    try:
        return _ok(await run_in_threadpool(match_checks.records_page, cid, check, bucket, offset, limit))
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from None


@router.get("/{cid}/checks/download")
async def download_checks(cid: str) -> Response:
    meta = _meta(cid)
    try:
        content = await run_in_threadpool(match_checks_excel.build, cid)
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from None
    safe = "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in meta["name"])[:60] or "match"
    return Response(content, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f'attachment; filename="{safe}_checks.xlsx"'})


@router.get("/jobs/{job}")
async def job_state(job: str) -> JSONResponse:
    with _jobs_lock:
        state = _jobs.get(job)
        data = None if state is None else {k: v for k, v in state.items() if k != "at"}
    return _ok(data, progress=progress.get(job))


@router.get("/{cid}/results")
async def results(cid: str, status: str = "", q: str = "", offset: int = Query(0, ge=0),
                  limit: int = Query(50, ge=1, le=500), sort: str = "", pattern: str = "",
                  rule: int = -1) -> JSONResponse:
    _meta(cid)
    return _ok(await run_in_threadpool(cross_match.rows_page, cid, status, q, offset, limit, sort, pattern, rule))


@router.get("/{cid}/groups/{g}/rows")
async def group_rows(cid: str, g: int, status: str = "", level: int = -1, q: str = "",
                     offset: int = Query(0, ge=0), limit: int = Query(50, ge=1, le=500), sort: str = "",
                     repeated: bool = False) -> JSONResponse:
    """One group on its own: its outcome, its own best match in the other system and the level reached."""
    _meta(cid)
    return _ok(await run_in_threadpool(cross_match.group_rows, cid, g, status, level, q, offset, limit, sort, repeated))


@router.get("/{cid}/flow/rows")
async def flow_rows(cid: str, step: int = -1, status: str = "", q: str = "", offset: int = Query(0, ge=0),
                    limit: int = Query(50, ge=1, le=500), sort: str = "") -> JSONResponse:
    """The matching flow: which step settled each record, and the record it found."""
    _meta(cid)
    return _ok(await run_in_threadpool(cross_match.flow_rows, cid, step, status, q, offset, limit, sort))


@router.post("/{cid}/decision")
async def decision(cid: str, payload: dict = Body(...)) -> JSONResponse:
    """A person's verdict on rows: same (exists), new_detail, different (new), or '' to undo."""
    _meta(cid)
    rows = payload.get("b_rows")
    if rows is None and payload.get("b_row") is not None:
        rows = [payload["b_row"]]
    try:
        return _ok(cross_match.decide(cid, [int(r) for r in rows or []], str(payload.get("decision", ""))))
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from None


@router.get("/{cid}/search")
async def search(cid: str, q: str = Query(..., min_length=1), scope: str = "mapped") -> JSONResponse:
    _meta(cid)
    return _ok(await run_in_threadpool(cross_match.search, cid, q, scope))


@router.get("/{cid}/reports")
async def list_reports(cid: str) -> JSONResponse:
    """Reports stored for this comparison, newest first."""
    _meta(cid)
    try:
        return _ok(await run_in_threadpool(match_reports.list_for, cid))
    except Exception as exc:
        logger.exception("Listing reports of %s failed", cid)
        return _ok([], error=f"Stored reports could not be read: {exc}")


@router.post("/{cid}/reports")
async def store_report(cid: str, payload: dict | None = Body(None)) -> JSONResponse:
    """Store the report as it is now (e.g. after review decisions)."""
    _meta(cid)
    note = str((payload or {}).get("note") or "Saved by hand")[:200]
    try:
        return _ok(await run_in_threadpool(_store_report, cid, note))
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from None


@router.get("/reports/{report_id}/download")
async def download_report(report_id: str) -> Response:
    found = await run_in_threadpool(match_reports.content, report_id)
    if found is None:
        raise HTTPException(404, "Report not found")
    row, content = found
    safe = "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in row["name"])[:60] or "match"
    stamp = (row["created_at"] or "")[:16].replace(":", "").replace("T", "_")
    return Response(content, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f'attachment; filename="{safe}_report_{stamp}.xlsx"'})


@router.delete("/reports/{report_id}")
async def delete_report(report_id: str) -> JSONResponse:
    if not await run_in_threadpool(match_reports.delete, report_id):
        raise HTTPException(404, "Report not found")
    return _ok()


@router.get("/{cid}/download")
async def download(cid: str, what: str = "report") -> Response:
    meta = _meta(cid)
    try:
        if what == "load":
            frame = await run_in_threadpool(cross_match.load_frame, cid)
            content = await run_in_threadpool(to_xlsx, {f"Load into {meta['sides']['a']['label']}"[:31]: frame})
        else:
            content = await run_in_threadpool(match_excel.build, cid)
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from None
    safe = "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in meta["name"])[:60] or "match"
    name = f"{safe}_{'load_file' if what == 'load' else 'match_report'}.xlsx"
    return Response(content, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f'attachment; filename="{name}"'})
