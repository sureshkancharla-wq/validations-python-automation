"""Excel → PostgreSQL: sheet/column mapping, DDL generation and background table loads."""

from __future__ import annotations

import io
import logging
import math
import re
import threading
import uuid
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
from psycopg2 import sql
from psycopg2.extras import Json, RealDictCursor

from app.config import UPLOAD_DIR
from app.services.eda_service import _as_text, _infer_type
from app.services.rules_service import _conn, _row

logger = logging.getLogger(__name__)

PGLOAD_DIR = UPLOAD_DIR / "pgload"
PGLOAD_DIR.mkdir(parents=True, exist_ok=True)

LOAD_MODES = ("recreate", "truncate", "append")
DEFAULT_SCHEMA = "excel_import"
_IDENT = re.compile(r"^[A-Za-z_][A-Za-z0-9_]{0,62}$")
_TYPE = re.compile(
    r"^(TEXT|VARCHAR\(\d{1,5}\)|SMALLINT|INTEGER|BIGINT|NUMERIC(\(\d{1,2},\s?\d{1,2}\))?|"
    r"DOUBLE PRECISION|DATE|TIMESTAMP|BOOLEAN)$"
)
# The application's own tables must never be dropped/overwritten by a load
_PROTECTED = {"sap_rules", "sap_projects", "eda_profiles", "excel_pg_mappings", "excel_pg_loads"}
_INT_RANGES = {"SMALLINT": 2**15, "INTEGER": 2**31, "BIGINT": 2**63}
_TRUE = {"x", "y", "yes", "true", "t", "1"}
_FALSE = {"n", "no", "false", "f", "0"}
_VARCHAR_STEPS = (10, 20, 40, 60, 80, 100, 255)
_MAX_EXAMPLES = 5

_executor = ThreadPoolExecutor(max_workers=1, thread_name_prefix="pg-load")
_active_loads: set[str] = set()
_lock = threading.Lock()


# ── Naming & type suggestion ───────────────────────────────────────────────

def to_identifier(name: Any, fallback: str = "col") -> str:
    """snake_case, Postgres-safe identifier (≤63 chars)."""
    s = re.sub(r"[^0-9A-Za-z]+", "_", str(name).replace("*", "")).strip("_").lower()
    if not s:
        s = fallback
    if s[0].isdigit():
        s = f"{fallback}_{s}"
    return s[:63]


def _dedupe(names: list[str]) -> list[str]:
    seen: dict[str, int] = {}
    out = []
    for n in names:
        if n in seen:
            seen[n] += 1
            n = f"{n[:59]}_{seen[n]}"
        else:
            seen[n] = 1
        out.append(n)
    return out


def _suggest_type(raw: pd.Series) -> tuple[str, int]:
    non_null = raw[raw.map(lambda v: not (v is None or (isinstance(v, float) and math.isnan(v))
                                           or (isinstance(v, str) and not v.strip())))]
    if non_null.empty:
        return "TEXT", 0
    text = _as_text(non_null)
    max_len = int(text.str.len().max())
    kind = _infer_type(non_null, text)
    if kind == "integer":
        nums = pd.to_numeric(text, errors="coerce").dropna()
        return ("INTEGER" if len(nums) and nums.abs().max() < 2**31 else "BIGINT"), max_len
    if kind == "decimal":
        return "NUMERIC", max_len
    if kind == "date":
        has_time = non_null.map(lambda v: isinstance(v, datetime) and (v.hour or v.minute or v.second)).any()
        return ("TIMESTAMP" if has_time else "DATE"), max_len
    if kind == "flag":
        lowered = set(text.str.strip().str.lower())
        if lowered <= {"true", "false"}:
            return "BOOLEAN", max_len
    if kind in ("flag", "code", "numeric code"):
        min_len = int(text.str.len().min())
        if kind == "flag" or min_len == max_len:  # fixed-length codes (e.g. SAP keys) keep an exact width
            step = max_len if kind != "flag" else next((s for s in _VARCHAR_STEPS if s >= max_len), None)
            return (f"VARCHAR({step})" if step else "TEXT"), max_len
    return "TEXT", max_len


# ── Reading files ──────────────────────────────────────────────────────────

def read_frames(path: Path) -> dict[str, pd.DataFrame]:
    if path.suffix.lower() == ".csv":
        frames = {path.stem: pd.read_csv(path, dtype=str, keep_default_na=False, na_values=[""])}
    else:
        try:
            frames = pd.read_excel(path, sheet_name=None, engine="calamine", dtype=object)
        except Exception:
            frames = pd.read_excel(path, sheet_name=None, dtype=object)
    out = {}
    for name, df in frames.items():
        df = df.dropna(how="all")
        df.columns = [str(c) for c in df.columns]
        out[str(name)] = df
    return out


def save_upload(content: bytes, filename: str) -> str:
    suffix = Path(filename).suffix.lower()
    token = uuid.uuid4().hex
    (PGLOAD_DIR / f"{token}{suffix}").write_bytes(content)
    return token


def upload_path(token: str) -> Path | None:
    if not re.fullmatch(r"[0-9a-f]{32}", token or ""):
        return None
    for p in PGLOAD_DIR.glob(f"{token}.*"):
        return p
    return None


def analyze(path: Path) -> list[dict[str, Any]]:
    """Per sheet: rows + columns with suggested target names/types and samples."""
    sheets = []
    for name, df in read_frames(path).items():
        cols = [c for c in df.columns if not c.startswith("Unnamed:") or df[c].notna().any()]
        targets = _dedupe([to_identifier(c) for c in cols])
        columns = []
        for c, target in zip(cols, targets):
            pg_type, max_len = _suggest_type(df[c])
            sample = [str(v)[:40] for v in df[c].dropna().head(3).tolist()]
            columns.append({
                "source": c, "suggested_name": target, "inferred_type": pg_type,
                "max_len": max_len, "null_pct": round(100 * df[c].isna().mean(), 1) if len(df) else 0.0,
                "sample": sample,
            })
        sheets.append({"name": name, "rows": len(df), "suggested_table": to_identifier(name, "sheet"), "columns": columns})
    return sheets


def default_sheet_mapping(sheet: dict[str, Any]) -> dict[str, Any]:
    return {
        "source_sheet": sheet["name"], "include": sheet["rows"] > 0, "table_name": sheet["suggested_table"],
        "status": "new", "rows": sheet["rows"],
        "columns": [{
            "source": c["source"], "target": c["suggested_name"], "type": c["inferred_type"],
            "inferred_type": c["inferred_type"], "include": True, "primary_key": False, "not_null": False,
            "status": "new", "sample": c["sample"], "null_pct": c["null_pct"],
        } for c in sheet["columns"]],
    }


def _family(pg_type: str) -> str:
    t = (pg_type or "").upper()
    if t in _INT_RANGES:
        return "int"
    if t.startswith("NUMERIC") or t == "DOUBLE PRECISION":
        return "num"
    if t in ("DATE", "TIMESTAMP"):
        return "date"
    if t == "BOOLEAN":
        return "bool"
    return "text"


def _type_conflict(chosen: str, inferred: str, max_len: int) -> bool:
    """True when the new file's data would not fit the type chosen in the saved mapping."""
    m = re.match(r"VARCHAR\((\d+)\)", (chosen or "").upper())
    if m:
        return max_len > int(m.group(1))
    c, i = _family(chosen), _family(inferred)
    if c == "text" or c == i:
        return False
    return not (c == "num" and i == "int")


def merge_mapping(analysis: list[dict[str, Any]], saved_sheets: list[dict[str, Any]] | None) -> list[dict[str, Any]]:
    """Apply a saved mapping to a (possibly updated) file: keep renames/types, flag new and missing items."""
    if not saved_sheets:
        fresh = [default_sheet_mapping(s) for s in analysis]
        for s in fresh:
            s["status"] = ""
            for c in s["columns"]:
                c["status"] = ""
        return fresh
    saved = {s["source_sheet"]: s for s in saved_sheets}
    merged = []
    for sheet in analysis:
        fresh = default_sheet_mapping(sheet)
        old = saved.pop(sheet["name"], None)
        if not old:
            merged.append(fresh)
            continue
        old_cols = {c["source"]: c for c in old.get("columns", [])}
        max_lens = {c["source"]: c["max_len"] for c in sheet["columns"]}
        cols = []
        for fc in fresh["columns"]:
            oc = old_cols.pop(fc["source"], None)
            if oc:
                conflict = _type_conflict(oc.get("type", ""), fc["inferred_type"], max_lens.get(fc["source"], 0))
                cols.append(fc | {k: oc[k] for k in ("target", "type", "include", "primary_key", "not_null") if k in oc}
                            | {"status": "type_changed" if conflict else "matched"})
            else:
                cols.append(fc)
        cols += [oc | {"status": "missing", "sample": [], "null_pct": None} for oc in old_cols.values()]
        merged.append(fresh | {"include": old.get("include", True), "table_name": old.get("table_name", fresh["table_name"]),
                               "status": "matched", "columns": cols})
    merged += [s | {"status": "missing", "rows": 0,
                    "columns": [c | {"status": "", "sample": [], "null_pct": None} for c in s.get("columns", [])]}
               for s in saved.values()]
    return merged


def clean_sheets_for_storage(sheets: list[dict[str, Any]]) -> list[dict[str, Any]]:
    keep_sheet = ("source_sheet", "include", "table_name")
    keep_col = ("source", "target", "type", "inferred_type", "include", "primary_key", "not_null")
    return [{**{k: s.get(k) for k in keep_sheet},
             "columns": [{k: c.get(k) for k in keep_col} for c in s.get("columns", [])]} for s in sheets]


# ── Validation & DDL ───────────────────────────────────────────────────────

def validate(schema: str, sheets: list[dict[str, Any]], mode: str) -> list[str]:
    errors = []
    if mode not in LOAD_MODES:
        errors.append(f"Unknown load mode '{mode}'.")
    if not _IDENT.match(schema or ""):
        errors.append(f"Invalid schema name '{schema}' (letters, digits, underscore; max 63).")
    tables_seen: dict[str, str] = {}
    included = [s for s in sheets if s.get("include") and s.get("status") != "missing"]
    if not included:
        errors.append("No sheets selected for loading.")
    for s in included:
        t, label = s.get("table_name", ""), s.get("source_sheet")
        if not _IDENT.match(t):
            errors.append(f"Sheet '{label}': invalid table name '{t}'.")
        elif t.lower() in tables_seen:
            errors.append(f"Table '{t}' is used by sheets '{tables_seen[t.lower()]}' and '{label}'.")
        else:
            tables_seen[t.lower()] = label
        if schema.lower() == "public" and t.lower() in _PROTECTED:
            errors.append(f"Table '{t}' is reserved by this application \u2014 choose another name.")
        cols = [c for c in s.get("columns", []) if c.get("include") and c.get("status") != "missing"]
        if not cols:
            errors.append(f"Sheet '{label}': no columns selected.")
        seen: set[str] = set()
        for c in cols:
            if not _IDENT.match(c.get("target", "")):
                errors.append(f"Sheet '{label}': invalid column name '{c.get('target')}' (source '{c['source']}').")
            elif c["target"].lower() in seen:
                errors.append(f"Sheet '{label}': duplicate column name '{c['target']}'.")
            seen.add(c.get("target", "").lower())
            if not _TYPE.match(str(c.get("type", "")).upper()):
                errors.append(f"Sheet '{label}': unsupported type '{c.get('type')}' for column '{c.get('target')}'.")
    return errors


def _columns_sql(cols: list[dict[str, Any]]) -> sql.Composable:
    parts = [sql.SQL("{} {}{}").format(
        sql.Identifier(c["target"]), sql.SQL(c["type"].upper()),
        sql.SQL(" NOT NULL") if c.get("not_null") or c.get("primary_key") else sql.SQL(""),
    ) for c in cols]
    pk = [c["target"] for c in cols if c.get("primary_key")]
    if pk:
        parts.append(sql.SQL("PRIMARY KEY ({})").format(sql.SQL(", ").join(map(sql.Identifier, pk))))
    return sql.SQL(",\n    ").join(parts)


def build_statements(schema: str, sheet: dict[str, Any], mode: str, present: set[str] | None = None) -> list[sql.Composable]:
    cols = [c for c in sheet["columns"] if c.get("include") and c.get("status") != "missing"
            and (present is None or c["source"] in present)]
    table = sql.Identifier(schema, sheet["table_name"])
    create = sql.SQL("CREATE TABLE {}{} (\n    {}\n)").format(
        sql.SQL("" if mode == "recreate" else "IF NOT EXISTS "), table, _columns_sql(cols))
    stmts: list[sql.Composable] = []
    if mode == "recreate":
        stmts.append(sql.SQL("DROP TABLE IF EXISTS {}").format(table))
    stmts.append(create)
    if mode != "recreate":
        stmts += [sql.SQL("ALTER TABLE {} ADD COLUMN IF NOT EXISTS {} {}").format(
            table, sql.Identifier(c["target"]), sql.SQL(c["type"].upper())) for c in cols]
    if mode == "truncate":
        stmts.append(sql.SQL("TRUNCATE TABLE {}").format(table))
    return stmts


def preview(schema: str, sheets: list[dict[str, Any]], mode: str) -> dict[str, Any]:
    """SQL that a load would run + which target tables already exist."""
    included = [s for s in sheets if s.get("include") and s.get("status") != "missing"]
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                "SELECT c.relname, GREATEST(c.reltuples, 0)::bigint FROM pg_class c "
                "JOIN pg_namespace n ON n.oid = c.relnamespace WHERE n.nspname = %s AND c.relkind = 'r'",
                (schema,),
            )
            existing = dict(cur.fetchall())
            script = [sql.SQL("CREATE SCHEMA IF NOT EXISTS {}").format(sql.Identifier(schema)).as_string(conn) + ";"]
            tables = []
            for s in included:
                stmts = build_statements(schema, s, mode)
                script += [st.as_string(conn) + ";" for st in stmts]
                script.append(f"-- COPY rows of sheet \"{s['source_sheet']}\" into {schema}.{s['table_name']}")
                t = s["table_name"]
                tables.append({"sheet": s["source_sheet"], "table": f"{schema}.{t}", "exists": t in existing,
                               "approx_rows": int(existing.get(t, 0))})
    return {"sql": "\n\n".join(script), "tables": tables}


# ── Value conversion ───────────────────────────────────────────────────────

def _is_blank(v: Any) -> bool:
    return v is None or (isinstance(v, float) and math.isnan(v)) or (isinstance(v, str) and not v.strip()) or v is pd.NaT


_DATE_FORMATS = ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S", "%Y%m%d", "%d.%m.%Y", "%d.%m.%Y %H:%M:%S",
                 "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d", "%d/%m/%Y %H:%M:%S")
_EXCEL_EPOCH = datetime(1899, 12, 30)


def _parse_datetime(v: Any) -> datetime | None:
    """Python datetime (not pandas ns) so SAP's open-ended 9999-12-31 stays valid."""
    if isinstance(v, pd.Timestamp):
        return v.to_pydatetime()
    if isinstance(v, datetime):
        return v
    if isinstance(v, date):
        return datetime(v.year, v.month, v.day)
    if isinstance(v, (int, float, np.integer, np.floating)) and not isinstance(v, bool):
        if float(v).is_integer() and 10000101 <= v <= 99991231:  # SAP DATS stored as a number (YYYYMMDD)
            try:
                return datetime.strptime(str(int(v)), "%Y%m%d")
            except ValueError:
                return None
        return _EXCEL_EPOCH + timedelta(days=float(v)) if 1 <= v < 2958466 else None  # Excel serial date
    s = str(v).strip()
    for fmt in _DATE_FORMATS:
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    return None


def _text(v: Any) -> str:
    if isinstance(v, float) and v.is_integer() and abs(v) < 1e15:
        return str(int(v))
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d") if (v.hour, v.minute, v.second) == (0, 0, 0) else v.isoformat(sep=" ")
    if isinstance(v, date):
        return v.isoformat()
    return str(v)


def convert(raw: pd.Series, pg_type: str) -> tuple[pd.Series, pd.Series]:
    """Convert a column to the target type. Returns (values, error_mask); failures become NULL."""
    t = pg_type.upper()
    blank = raw.map(_is_blank)
    s = raw.where(~blank, None)
    if t in _INT_RANGES or t.startswith("NUMERIC") or t == "DOUBLE PRECISION":
        txt = s.map(lambda v: v if isinstance(v, (int, float, np.integer, np.floating)) and not isinstance(v, bool)
                    else (str(v).strip().replace(" ", "") if v is not None else None))
        num = pd.to_numeric(txt, errors="coerce")
        ok = num.notna()
        if t in _INT_RANGES:
            ok &= (num == np.floor(num)) & (num.abs() < _INT_RANGES[t])
            out = num.where(ok).astype("Int64")
        else:
            out = num.where(ok)
    elif t in ("DATE", "TIMESTAMP"):
        parsed = s.map(lambda v: _parse_datetime(v) if v is not None else None)
        ok = parsed.notna()
        out = parsed.map(lambda d: (d.date() if t == "DATE" else d) if d is not None else None)
    elif t == "BOOLEAN":
        low = s.map(lambda v: _text(v).strip().lower() if v is not None else None)
        out = low.map(lambda v: True if v in _TRUE else (False if v in _FALSE else None))
        ok = out.notna()
    else:
        out = s.map(lambda v: _text(v) if v is not None else None)
        m = re.match(r"VARCHAR\((\d+)\)", t)
        ok = out.notna()
        if m:
            ok &= out.str.len() <= int(m.group(1))
            out = out.where(ok, None)
    errors = s.notna() & ~ok
    return out, errors


# ── Persistence ────────────────────────────────────────────────────────────

def list_mappings(project_id: str) -> list[dict[str, Any]]:
    sql_text = """
        SELECT m.mapping_id, m.name, m.source_filename, m.target_schema, m.load_mode, m.created_at, m.updated_at,
               jsonb_array_length(m.sheets) AS sheet_count,
               l.status AS last_status, l.finished_at AS last_loaded_at
        FROM excel_pg_mappings m
        LEFT JOIN LATERAL (SELECT status, finished_at FROM excel_pg_loads
                           WHERE mapping_id = m.mapping_id ORDER BY created_at DESC LIMIT 1) l ON TRUE
        WHERE m.project_id = %s ORDER BY m.updated_at DESC
    """
    with _conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute(sql_text, (project_id,))
            return [_fmt(r) for r in cur.fetchall()]


def get_mapping(mapping_id: str, project_id: str) -> dict[str, Any] | None:
    with _conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("SELECT * FROM excel_pg_mappings WHERE mapping_id = %s AND project_id = %s", (mapping_id, project_id))
            r = cur.fetchone()
            return _fmt(r) if r else None


def mapping_name_taken(project_id: str, name: str, exclude_id: str = "") -> bool:
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT 1 FROM excel_pg_mappings WHERE project_id = %s AND LOWER(name) = LOWER(%s) AND mapping_id <> %s",
                        (project_id, name, exclude_id))
            return cur.fetchone() is not None


def save_mapping(project_id: str, data: dict[str, Any], mapping_id: str | None = None) -> dict[str, Any]:
    fields = {
        "name": data["name"], "source_filename": data.get("source_filename", ""),
        "target_schema": data["target_schema"], "load_mode": data["load_mode"],
        "sheets": Json(clean_sheets_for_storage(data["sheets"])), "last_upload_token": data.get("upload_token", ""),
    }
    with _conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            if mapping_id:
                cur.execute(
                    sql.SQL("UPDATE excel_pg_mappings SET {}, updated_at = NOW() WHERE mapping_id = %s AND project_id = %s RETURNING *")
                    .format(sql.SQL(", ").join(sql.SQL("{} = %s").format(sql.Identifier(k)) for k in fields)),
                    [*fields.values(), mapping_id, project_id],
                )
            else:
                cur.execute(
                    sql.SQL("INSERT INTO excel_pg_mappings (mapping_id, project_id, {}) VALUES (%s, %s, {}) RETURNING *").format(
                        sql.SQL(", ").join(map(sql.Identifier, fields)), sql.SQL(", ").join(sql.Placeholder() * len(fields))),
                    [uuid.uuid4().hex[:12], project_id, *fields.values()],
                )
            r = cur.fetchone()
        conn.commit()
    return _fmt(r)


def delete_mapping(mapping_id: str, project_id: str) -> bool:
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute("DELETE FROM excel_pg_loads WHERE mapping_id = %s AND project_id = %s", (mapping_id, project_id))
            cur.execute("DELETE FROM excel_pg_mappings WHERE mapping_id = %s AND project_id = %s", (mapping_id, project_id))
            deleted = cur.rowcount > 0
        conn.commit()
    return deleted


def _fmt(r: dict) -> dict[str, Any]:
    d = _row(r)
    for k in ("started_at", "finished_at", "last_loaded_at"):
        if d.get(k) is not None and not isinstance(d[k], str):
            d[k] = d[k].isoformat()
    return d


def _update_load(load_id: str, **fields: Any) -> None:
    if "summary" in fields:
        fields["summary"] = Json(fields["summary"])
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                sql.SQL("UPDATE excel_pg_loads SET {} WHERE load_id = %s").format(
                    sql.SQL(", ").join(sql.SQL("{} = %s").format(sql.Identifier(k)) for k in fields)),
                [*fields.values(), load_id],
            )
        conn.commit()


def get_load(load_id: str, project_id: str) -> dict[str, Any] | None:
    with _conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("SELECT * FROM excel_pg_loads WHERE load_id = %s AND project_id = %s", (load_id, project_id))
            r = cur.fetchone()
    if not r:
        return None
    load = _fmt(r)
    with _lock:
        orphaned = load["status"] in ("queued", "running") and load_id not in _active_loads
    if orphaned:
        _update_load(load_id, status="failed", finished_at=datetime.now(),
                     error="Interrupted \u2014 the server restarted while this load was running.")
        load.update(status="failed", error="Interrupted \u2014 the server restarted while this load was running.")
    return load


def list_loads(project_id: str, mapping_id: str, limit: int = 20) -> list[dict[str, Any]]:
    with _conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute(
                "SELECT load_id, mapping_id, status, mode, target_schema, source_filename, error, created_at, "
                "started_at, finished_at, summary->'totals' AS totals FROM excel_pg_loads "
                "WHERE project_id = %s AND mapping_id = %s ORDER BY created_at DESC LIMIT %s",
                (project_id, mapping_id, limit),
            )
            return [_fmt(r) for r in cur.fetchall()]


# ── Background load ────────────────────────────────────────────────────────

def start_load(project_id: str, mapping_id: str | None, path: Path, source_filename: str,
               schema: str, sheets: list[dict[str, Any]], mode: str) -> str:
    load_id = uuid.uuid4().hex[:12]
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                "INSERT INTO excel_pg_loads (load_id, mapping_id, project_id, status, mode, target_schema, source_filename) "
                "VALUES (%s, %s, %s, 'queued', %s, %s, %s)",
                (load_id, mapping_id, project_id, mode, schema, source_filename),
            )
        conn.commit()
    with _lock:
        _active_loads.add(load_id)
    _executor.submit(_run_load, load_id, path, schema, sheets, mode)
    return load_id


def _run_load(load_id: str, path: Path, schema: str, sheets: list[dict[str, Any]], mode: str) -> None:
    _update_load(load_id, status="running", started_at=datetime.now())
    results: list[dict[str, Any]] = []
    current = ""
    try:
        frames = read_frames(path)
        included = [s for s in sheets if s.get("include") and s.get("status") != "missing"]
        with _conn() as conn:
            try:
                with conn.cursor() as cur:
                    cur.execute(sql.SQL("CREATE SCHEMA IF NOT EXISTS {}").format(sql.Identifier(schema)))
                    for sheet in included:
                        current = sheet["source_sheet"]
                        results.append(_load_sheet(cur, conn, schema, sheet, frames.get(current), mode))
                    current = ""
                conn.commit()
            except Exception:
                conn.rollback()
                raise
        totals = {"tables": len(results), "rows": sum(r["rows_loaded"] for r in results),
                  "conversion_errors": sum(e["count"] for r in results for e in r["conversion_errors"])}
        _update_load(load_id, status="succeeded", finished_at=datetime.now(),
                     summary={"sheets": results, "totals": totals})
    except Exception as exc:
        logger.exception("Excel→PG load %s failed", load_id)
        msg = str(getattr(exc, "pgerror", None) or exc).strip()
        _update_load(load_id, status="failed", finished_at=datetime.now(),
                     error=(f"Sheet '{current}': " if current else "") + msg + " \u2014 nothing was committed.",
                     summary={"sheets": results})
    finally:
        with _lock:
            _active_loads.discard(load_id)


def _load_sheet(cur, conn, schema: str, sheet: dict[str, Any], df: pd.DataFrame | None, mode: str) -> dict[str, Any]:
    if df is None:
        raise ValueError(f"Sheet '{sheet['source_sheet']}' is not in the uploaded file.")
    present = set(df.columns)
    cols = [c for c in sheet["columns"] if c.get("include") and c.get("status") != "missing" and c["source"] in present]
    skipped = [c["source"] for c in sheet["columns"] if c.get("include") and c["source"] not in present]
    for st in build_statements(schema, sheet, mode, present):
        cur.execute(st)

    out = pd.DataFrame(index=df.index)
    conv_errors = []
    for c in cols:
        values, err = convert(df[c["source"]], c["type"])
        out[c["target"]] = values
        if err.any():
            bad = df[c["source"]][err]
            conv_errors.append({
                "column": c["target"], "source": c["source"], "type": c["type"].upper(), "count": int(err.sum()),
                "examples": [{"row": int(i) + 2, "value": _text(v)[:60]} for i, v in bad.head(_MAX_EXAMPLES).items()],
            })

    buf = io.StringIO()
    out.to_csv(buf, index=False, header=False, date_format="%Y-%m-%d %H:%M:%S")
    buf.seek(0)
    copy = sql.SQL("COPY {} ({}) FROM STDIN WITH (FORMAT csv)").format(
        sql.Identifier(schema, sheet["table_name"]), sql.SQL(", ").join(sql.Identifier(c["target"]) for c in cols))
    cur.copy_expert(copy.as_string(conn), buf)
    return {
        "sheet": sheet["source_sheet"], "table": f"{schema}.{sheet['table_name']}", "rows_loaded": len(out),
        "columns": len(cols), "skipped_missing_columns": skipped, "conversion_errors": conv_errors,
    }
