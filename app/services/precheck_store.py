"""Persistence for pre-check runs and every source row behind their results."""

from __future__ import annotations

import json
import os
from typing import Any, Iterable

from psycopg2.extras import Json, RealDictCursor

from app.services import field_meanings
from app.services.precheck_core import field_ref, field_summary, rule_ref, summarize
from app.services.rules_service import _conn, _row

_RECORD_COLS = "check_key, bucket, sheet, row_no, object_key, material_type, value, detail"


def _json(value: Any) -> Json:
    # PostgreSQL text cannot hold NUL characters
    return Json(value, dumps=lambda v: json.dumps(v).replace("\\u0000", ""))


def save_run(run_id: str, project_id: str, profile_id: str, options: dict[str, Any], parts: Iterable[Any]) -> None:
    """Store a run, replacing the previous run of the same profile.

    `parts` is consumed lazily: finished parts are written while the remaining checks are still computing.
    Everything is one transaction, so a failed run leaves the previous one in place.
    """
    results: list[dict[str, Any]] = []
    groups: list[dict[str, Any]] = []
    fields: list[dict[str, Any]] = []
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute("DELETE FROM precheck_runs WHERE profile_id = %s AND project_id = %s", (profile_id, project_id))
            cur.execute("INSERT INTO precheck_runs (run_id, project_id, profile_id, options, summary, results) "
                        "VALUES (%s, %s, %s, %s, '{}', '[]')", (run_id, project_id, profile_id, _json(options)))
            for part in parts:
                results.extend(part.results)
                groups.extend(part.groups)
                fields.extend(part.fields)
                with open(part.records_path, encoding="utf-8", newline="") as handle:
                    cur.copy_expert(f"COPY precheck_records (run_id, seq, {_RECORD_COLS}) FROM STDIN "
                                    "WITH (FORMAT csv, ENCODING 'UTF8')", handle, size=1 << 20)
                os.unlink(part.records_path)
            cur.execute("UPDATE precheck_runs SET summary = %s, results = %s, dup_groups = %s WHERE run_id = %s",
                        (_json({**summarize(results), "fields": field_summary(fields, results)}),
                         _json(results), _json(groups), run_id))
        conn.commit()


def get_run(profile_id: str, project_id: str, with_groups: bool = False) -> dict[str, Any] | None:
    columns = "run_id, project_id, profile_id, options, summary, results, created_at"
    with _conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute(
                f"SELECT {columns}{', dup_groups' if with_groups else ''} FROM precheck_runs "
                "WHERE profile_id = %s AND project_id = %s", (profile_id, project_id),
            )
            row = cur.fetchone()
            if not row:
                return None
            run = _row(row)
            for result in run["results"]:
                result["rule_ref"] = rule_ref(project_id, result)
            fields = run["summary"].get("fields", [])
            meaning = field_meanings.meanings(f["field"] for f in fields)
            for item in fields:
                item["rule_ref"] = field_ref(project_id, run["options"].get("domain"), item["field"])
                item["meaning"] = meaning.get(str(item["field"]), "")
            return run


def _fetch(cur: Any, run: dict[str, Any], check_key: str, bucket: str, limit: int | None, offset: int) -> list[dict]:
    cur.execute(f"SELECT {_RECORD_COLS} FROM precheck_records WHERE run_id = %s AND check_key = %s AND bucket = %s "
                "ORDER BY seq LIMIT %s OFFSET %s", (run["run_id"], check_key, bucket, limit, offset))
    shared = next((r.get("detail", "") for r in run["results"] if r["key"] == check_key), "")
    return [{**row, "detail": row["detail"] or shared} for row in cur.fetchall()]


def records(run: dict[str, Any], check_key: str, bucket: str = "", limit: int | None = None,
            offset: int = 0) -> tuple[list[dict[str, Any]], int]:
    with _conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("SELECT COUNT(*) AS n FROM precheck_records WHERE run_id = %s AND check_key = %s AND bucket = %s",
                        (run["run_id"], check_key, bucket))
            total = cur.fetchone()["n"]
            return _fetch(cur, run, check_key, bucket, limit, offset), total


def failing_records(run: dict[str, Any], per_check: int) -> list[dict[str, Any]]:
    """First `per_check` rows of every failed check, in check order (count buckets are left out)."""
    out: list[dict[str, Any]] = []
    with _conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            for result in run["results"]:
                if result["status"] == "failed":
                    out.extend(_fetch(cur, run, result["key"], "", per_check, 0))
    return out
