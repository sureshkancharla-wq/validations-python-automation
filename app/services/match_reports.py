"""Reports of cross-system matches, stored in the database when a run ends, so they can be downloaded later
(also after the files or the field map change, or the server restarts)."""

from __future__ import annotations

import gzip
import uuid
from typing import Any

import psycopg2
from psycopg2.extras import Json, RealDictCursor

from app.services.rules_service import _conn

_DDL = """
CREATE TABLE IF NOT EXISTS match_reports (
    report_id      VARCHAR(12)  PRIMARY KEY,
    comparison_id  VARCHAR(12)  NOT NULL,
    project_id     VARCHAR(12)  NOT NULL DEFAULT '',
    name           TEXT         NOT NULL,
    label_a        TEXT         NOT NULL DEFAULT '',
    label_b        TEXT         NOT NULL DEFAULT '',
    rows_a         INTEGER      NOT NULL DEFAULT 0,
    rows_b         INTEGER      NOT NULL DEFAULT 0,
    counts         JSONB        NOT NULL DEFAULT '{}',
    note           TEXT         NOT NULL DEFAULT '',
    report_size    INTEGER      NOT NULL DEFAULT 0,
    report         BYTEA        NOT NULL,
    created_at     TIMESTAMPTZ  NOT NULL DEFAULT NOW()
);
CREATE INDEX IF NOT EXISTS match_reports_comparison ON match_reports (comparison_id, created_at DESC);
"""
_ready = False
_COLS = "report_id, comparison_id, project_id, name, label_a, label_b, rows_a, rows_b, counts, note, report_size, created_at"


def _ensure_table(cur: Any) -> None:
    global _ready
    if not _ready:
        cur.execute(_DDL)
        cur.connection.commit()
        _ready = True


def _out(row: dict[str, Any]) -> dict[str, Any]:
    row = dict(row)
    row["created_at"] = row["created_at"].isoformat() if row.get("created_at") else None
    return row


def save(meta: dict[str, Any], summary: dict[str, Any], content: bytes, note: str = "") -> dict[str, Any]:
    """Store an Excel report (compressed). Returns its row without the file."""
    report_id = uuid.uuid4().hex[:12]
    last = summary.get("last_run") or {}
    with _conn() as conn, conn.cursor(cursor_factory=RealDictCursor) as cur:
        _ensure_table(cur)
        cur.execute(
            f"INSERT INTO match_reports (report_id, comparison_id, project_id, name, label_a, label_b, rows_a, rows_b,"
            f" counts, note, report_size, report) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s) RETURNING {_COLS}",
            (report_id, meta["id"], meta.get("project_id") or "", meta["name"], meta["sides"]["a"]["label"],
             meta["sides"]["b"]["label"], int(last.get("rows_a") or 0), int(last.get("rows_b") or 0),
             Json(summary.get("counts") or {}), note, len(content), psycopg2.Binary(gzip.compress(content, 6))))
        row = cur.fetchone()
        conn.commit()
    return _out(row)


def list_for(comparison_id: str) -> list[dict[str, Any]]:
    with _conn() as conn, conn.cursor(cursor_factory=RealDictCursor) as cur:
        _ensure_table(cur)
        cur.execute(f"SELECT {_COLS} FROM match_reports WHERE comparison_id = %s ORDER BY created_at DESC",
                    (comparison_id,))
        return [_out(r) for r in cur.fetchall()]


def content(report_id: str) -> tuple[dict[str, Any], bytes] | None:
    with _conn() as conn, conn.cursor(cursor_factory=RealDictCursor) as cur:
        _ensure_table(cur)
        cur.execute(f"SELECT {_COLS}, report FROM match_reports WHERE report_id = %s", (report_id,))
        row = cur.fetchone()
    if row is None:
        return None
    data = gzip.decompress(bytes(row.pop("report")))
    return _out(row), data


def delete(report_id: str) -> bool:
    with _conn() as conn, conn.cursor() as cur:
        _ensure_table(cur)
        cur.execute("DELETE FROM match_reports WHERE report_id = %s", (report_id,))
        gone = cur.rowcount > 0
        conn.commit()
    return gone


def delete_for(comparison_id: str) -> None:
    with _conn() as conn, conn.cursor() as cur:
        _ensure_table(cur)
        cur.execute("DELETE FROM match_reports WHERE comparison_id = %s", (comparison_id,))
        conn.commit()
