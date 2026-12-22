"""SAP configuration tables (T134, T006, T023 …) uploaded once per project and used by every check run.

Rules such as "MTART EXISTS IN T134" and the material pre-checks look values up in them when the checked file has
no sheet of that name. Tables are stored as compressed text, so codes such as "0001" keep their leading zeros.
"""

from __future__ import annotations

import gzip
import io
import re
import uuid
from typing import Any

import pandas as pd
import psycopg2
from psycopg2.extras import Json, RealDictCursor

from app.services.precheck_core import to_text
from app.services.rules_service import _conn, _row

MAX_TABLE_ROWS = 1_000_000
_GENERIC_SHEET = re.compile(r"(?i)sheet\s*\d*|data|table\d*|export\d*")

_DDL = """
CREATE TABLE IF NOT EXISTS project_config_tables (
    table_id     VARCHAR(12)  PRIMARY KEY,
    project_id   VARCHAR(12)  NOT NULL,
    name         TEXT         NOT NULL,
    filename     TEXT         NOT NULL DEFAULT '',
    columns      JSONB        NOT NULL DEFAULT '[]',
    row_count    INTEGER      NOT NULL DEFAULT 0,
    data         BYTEA        NOT NULL,
    uploaded_at  TIMESTAMPTZ  NOT NULL DEFAULT NOW(),
    UNIQUE (project_id, name)
);
"""
_ready = False


def _ensure_table(cur: Any) -> None:
    global _ready
    if not _ready:
        cur.execute(_DDL)
        cur.connection.commit()        # also when the caller only reads, so the table is not rolled back
        _ready = True


def clean_name(name: str) -> str:
    """Table names are compared upper-case without surrounding spaces, e.g. ' t134 ' -> 'T134'."""
    text = re.sub(r"[^A-Za-z0-9_/ .-]", "", name).strip().upper()
    return re.sub(r"\s+", " ", text)[:60]


def _tables_in_upload(frames: dict[str, pd.DataFrame], filename: str, name: str) -> dict[str, pd.DataFrame]:
    """One table per sheet, named after the sheet; a single sheet takes the given name or the file name."""
    stem = filename.rsplit(".", 1)[0]
    out: dict[str, pd.DataFrame] = {}
    for sheet, df in frames.items():
        if len(frames) == 1:
            table = name or (stem if _GENERIC_SHEET.fullmatch(sheet.strip()) else sheet)
        else:
            table = sheet
        table = clean_name(table)
        if table and df.shape[1]:
            out[table] = df
    return out


def _encode(df: pd.DataFrame) -> tuple[bytes, list[str]]:
    text = pd.DataFrame({str(c): df[c].map(to_text) for c in df.columns})
    return gzip.compress(text.to_csv(index=False).encode("utf-8"), 6), list(text.columns)


def _decode(data: bytes) -> pd.DataFrame:
    return pd.read_csv(io.BytesIO(gzip.decompress(bytes(data))), dtype=str, keep_default_na=False)


def save_upload(project_id: str, frames: dict[str, pd.DataFrame], filename: str, name: str = "") -> list[dict[str, Any]]:
    """Store every table of an uploaded file, replacing tables of the same name in the project."""
    tables = _tables_in_upload(frames, filename, clean_name(name))
    if not tables:
        raise ValueError("The file has no table with columns.")
    too_big = [t for t, df in tables.items() if len(df) > MAX_TABLE_ROWS]
    if too_big:
        raise ValueError(f"{', '.join(too_big)} has more than {MAX_TABLE_ROWS:,} rows; config tables are expected to be smaller.")
    with _conn() as conn:
        with conn.cursor() as cur:
            _ensure_table(cur)
            for table, df in tables.items():
                data, columns = _encode(df)
                cur.execute(
                    "INSERT INTO project_config_tables (table_id, project_id, name, filename, columns, row_count, data) "
                    "VALUES (%s, %s, %s, %s, %s, %s, %s) ON CONFLICT (project_id, name) DO UPDATE SET "
                    "filename = EXCLUDED.filename, columns = EXCLUDED.columns, row_count = EXCLUDED.row_count, "
                    "data = EXCLUDED.data, uploaded_at = NOW()",
                    (str(uuid.uuid4())[:12], project_id, table, filename[:200], Json(columns), len(df), psycopg2.Binary(data)))
        conn.commit()
    saved = set(tables)
    return [t for t in list_tables(project_id) if t["name"] in saved]


def list_tables(project_id: str) -> list[dict[str, Any]]:
    with _conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            _ensure_table(cur)
            cur.execute("SELECT table_id, name, filename, columns, row_count, uploaded_at FROM project_config_tables "
                        "WHERE project_id = %s ORDER BY name", (project_id,))
            rows = [_row(r) for r in cur.fetchall()]
        conn.commit()
    for r in rows:
        r["uploaded_at"] = r["uploaded_at"].isoformat() if hasattr(r["uploaded_at"], "isoformat") else r["uploaded_at"]
    return rows


def load(project_id: str) -> dict[str, pd.DataFrame]:
    """All config tables of a project, by name, ready to be used as reference sheets."""
    with _conn() as conn:
        with conn.cursor() as cur:
            _ensure_table(cur)
            cur.execute("SELECT name, data FROM project_config_tables WHERE project_id = %s ORDER BY name", (project_id,))
            rows = cur.fetchall()
        conn.commit()
    return {name: _decode(data) for name, data in rows}


def delete(project_id: str, table_id: str) -> bool:
    with _conn() as conn:
        with conn.cursor() as cur:
            _ensure_table(cur)
            cur.execute("DELETE FROM project_config_tables WHERE table_id = %s AND project_id = %s", (table_id, project_id))
            found = cur.rowcount > 0
        conn.commit()
    return found


def delete_project(cur: Any, project_id: str) -> None:
    _ensure_table(cur)
    cur.execute("DELETE FROM project_config_tables WHERE project_id = %s", (project_id,))


def prompt_note(tables: list[dict[str, Any]]) -> str:
    """Tells the AI which config tables can be named in EXISTS IN conditions."""
    if not tables:
        return ""
    lines = "\n".join(f"- {t['name']} ({t['row_count']:,} rows): {', '.join(t['columns'][:12])}" for t in tables[:40])
    return ("\n\nCONFIG TABLES uploaded for this project. Prefer EXISTS IN <table> over a value list when a table holds the "
            f"field's codes (e.g. field MTART: EXISTS IN T134; field MEINS: EXISTS IN T006 (MSEHI)):\n{lines}")
