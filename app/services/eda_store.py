"""Persistence for Data Profiling (EDA) history — one row per profiled file, scoped to a project."""

from __future__ import annotations

import uuid
from typing import Any

import pandas as pd
import psycopg2
from psycopg2.extras import Json, RealDictCursor

from app.services import frame_cache
from app.services.eda_service import load_frames
from app.services.rules_service import _conn, _row, purge_files

_CHUNK = 8 * 1024 * 1024

_SUMMARY_COLS = "profile_id, project_id, filename, file_size, sheet_count, total_rows, total_columns, created_at, file_hash"


def _store_file(cur: Any, content: bytes) -> str:
    """Keep the uploaded file once, however many profiles use it."""
    digest = frame_cache.file_hash(content)
    cur.execute("INSERT INTO eda_files (file_hash, file_size) VALUES (%s, %s) ON CONFLICT DO NOTHING", (digest, len(content)))
    if cur.rowcount:
        view = memoryview(content)
        for seq, start in enumerate(range(0, len(content), _CHUNK)):
            cur.execute("INSERT INTO eda_file_chunks (file_hash, seq, data) VALUES (%s, %s, %s)",
                        (digest, seq, psycopg2.Binary(view[start:start + _CHUNK])))
    return digest


def attach_file(profile_id: str, content: bytes) -> None:
    """Keep the file of a profile made before files were stored."""
    with _conn() as conn:
        with conn.cursor() as cur:
            digest = _store_file(cur, content)
            cur.execute("UPDATE eda_profiles SET file_hash = %s WHERE profile_id = %s", (digest, profile_id))
        conn.commit()


def stored_content(digest: str) -> bytes:
    """The bytes of a stored file."""
    content = bytearray()
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT COUNT(*) FROM eda_file_chunks WHERE file_hash = %s", (digest,))
            for seq in range(cur.fetchone()[0]):
                cur.execute("SELECT data FROM eda_file_chunks WHERE file_hash = %s AND seq = %s", (digest, seq))
                content += cur.fetchone()[0]
    return bytes(content)


def stored_parsed(digest: str, filename: str) -> tuple[dict[str, pd.DataFrame], set[str]]:
    """(sheets, names of sheets whose description row was removed) of a stored file: from the parsed copy on disk,
    else read again from the database."""
    parsed = frame_cache.load(digest, "." + filename.lower().rpartition(".")[2])
    if parsed is None:
        parsed = load_frames(stored_content(digest), filename)
    return parsed


def stored_frames(digest: str, filename: str) -> dict[str, pd.DataFrame]:
    """Sheets of a stored file: from the parsed copy on disk, else read again from the database."""
    return stored_parsed(digest, filename)[0]


def get_report(profile_id: str, version: str) -> bytes | None:
    """Excel report generated earlier, unless the checks were run again since."""
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT content FROM eda_reports WHERE profile_id = %s AND version = %s", (profile_id, version))
            row = cur.fetchone()
            return bytes(row[0]) if row else None


def save_report(profile_id: str, version: str, content: bytes) -> None:
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute("INSERT INTO eda_reports (profile_id, version, content) VALUES (%s, %s, %s) "
                        "ON CONFLICT (profile_id) DO UPDATE SET version = EXCLUDED.version, content = EXCLUDED.content, "
                        "created_at = NOW()", (profile_id, version, psycopg2.Binary(content)))
        conn.commit()


def new_profile_id() -> str:
    return str(uuid.uuid4())[:12]


def save_profile(
    project_id: str, content: bytes, profile: dict[str, Any], prompt: dict[str, Any], profile_id: str | None = None,
) -> dict[str, Any]:
    sql = f"""
        INSERT INTO eda_profiles
          (profile_id, project_id, filename, file_size, sheet_count, total_rows, total_columns, profile, prompt, file_hash)
        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
        RETURNING {_SUMMARY_COLS}
    """
    params = (
        profile_id or new_profile_id(), project_id, profile["filename"][:300], len(content),
        profile["sheet_count"], profile["total_rows"], profile["total_columns"], Json(profile), Json(prompt),
    )
    with _conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute(sql, (*params, _store_file(cur, content)))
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
            purge_files(cur)
        conn.commit()
    return deleted
