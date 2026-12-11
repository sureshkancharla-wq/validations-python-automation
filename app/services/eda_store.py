"""Persistence for Data Profiling (EDA) history — one row per profiled file, scoped to a project."""

from __future__ import annotations

import uuid
from typing import Any

from psycopg2.extras import Json, RealDictCursor

from app.services.rules_service import _conn, _row

_SUMMARY_COLS = "profile_id, project_id, filename, file_size, sheet_count, total_rows, total_columns, created_at"


def save_profile(project_id: str, file_size: int, profile: dict[str, Any], prompt: dict[str, Any]) -> dict[str, Any]:
    sql = f"""
        INSERT INTO eda_profiles
          (profile_id, project_id, filename, file_size, sheet_count, total_rows, total_columns, profile, prompt)
        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
        RETURNING {_SUMMARY_COLS}
    """
    params = (
        str(uuid.uuid4())[:12], project_id, profile["filename"][:300], file_size,
        profile["sheet_count"], profile["total_rows"], profile["total_columns"], Json(profile), Json(prompt),
    )
    with _conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute(sql, params)
            result = cur.fetchone()
        conn.commit()
    return _row(result)


def list_profiles(project_id: str, limit: int = 100) -> list[dict[str, Any]]:
    with _conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute(
                f"SELECT {_SUMMARY_COLS} FROM eda_profiles WHERE project_id = %s ORDER BY created_at DESC LIMIT %s",
                (project_id, limit),
            )
            return [_row(r) for r in cur.fetchall()]


def get_profile(profile_id: str, project_id: str) -> dict[str, Any] | None:
    with _conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute(
                "SELECT * FROM eda_profiles WHERE profile_id = %s AND project_id = %s", (profile_id, project_id)
            )
            r = cur.fetchone()
            return _row(r) if r else None


def delete_profile(profile_id: str, project_id: str) -> bool:
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                "DELETE FROM eda_profiles WHERE profile_id = %s AND project_id = %s", (profile_id, project_id)
            )
            deleted = cur.rowcount > 0
        conn.commit()
    return deleted
