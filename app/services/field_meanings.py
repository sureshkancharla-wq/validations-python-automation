"""Meanings of fields that the built-in SAP dictionary does not know, kept in the database.

The built-in dictionary (sap_fields) stays the first source. A column it does not know (a technical name such as
VPSTA, or a description header such as "Revision Valid From") is looked up here. Missing ones are asked from the AI
once, in batches, and stored; a meaning the user typed in wins over the AI and is never overwritten.
"""

from __future__ import annotations

import json
import logging
import re
import threading
from typing import Any, Callable, Iterable

from psycopg2.extras import RealDictCursor

from app.services import sap_fields
from app.services.precheck_core import FIELD_ALIASES, norm
from app.services.rules_service import _conn

logger = logging.getLogger(__name__)

BATCH = 80              # columns per AI question
MAX_PER_RUN = 400       # columns asked after one check run; the rest are asked after the next run

_DDL = """
CREATE TABLE IF NOT EXISTS sap_field_meanings (
    field_key       TEXT         PRIMARY KEY,
    column_name     TEXT         NOT NULL,
    technical_name  TEXT         NOT NULL DEFAULT '',
    table_name      TEXT         NOT NULL DEFAULT '',
    meaning         TEXT         NOT NULL DEFAULT '',
    source          TEXT         NOT NULL DEFAULT 'ai',
    updated_at      TIMESTAMPTZ  NOT NULL DEFAULT NOW()
);
"""
_ready = False
_filling = threading.Lock()     # one fill at a time, so two page loads do not ask about the same fields

SYSTEM = (
    "You are an SAP master data expert. You get column headers from SAP data migration extracts, each with the sheet "
    "it comes from. A header is either an SAP technical field name (e.g. VPSTA) or a description (e.g. 'Revision Valid "
    "From'). For each header give the SAP technical field name, the SAP table that holds it and its meaning in at most "
    "8 words, in English. Use the standard SAP names (MARA, MARC, MAKT, MARM, MBEW, MVKE, ...). If you are not sure "
    "what a header is, give empty strings: never guess. Answer with JSON only, in this form: "
    '{"fields": [{"column": "<header as given>", "technical_name": "", "table": "", "meaning": ""}]}'
)


def _ensure_table(cur: Any) -> None:
    global _ready
    if not _ready:
        cur.execute(_DDL)
        _seed_builtin(cur)
        cur.connection.commit()        # also when the caller only reads, so the table is not rolled back
        _ready = True


def _seed_builtin(cur: Any) -> None:
    """The built-in SAP field list, copied into the table so it holds every known field; kept up to date on start."""
    rows = []
    for name, field in sap_fields.FIELDS.items():
        for column in {name, *FIELD_ALIASES.get(name, ())}:
            rows.append((key(column), column, name, field.table, field.label))
    cur.executemany(
        """INSERT INTO sap_field_meanings (field_key, column_name, technical_name, table_name, meaning, source)
           VALUES (%s, %s, %s, %s, %s, 'builtin')
           ON CONFLICT (field_key) DO UPDATE SET technical_name = EXCLUDED.technical_name, table_name = EXCLUDED.table_name,
               meaning = EXCLUDED.meaning, updated_at = NOW()
           WHERE sap_field_meanings.source = 'builtin'""", rows)


def key(column: str) -> str:
    """Headers are compared without case, spaces or punctuation: 'Cons. Indicator' = 'CONS INDICATOR'."""
    return norm(str(column))


def _builtin(column: str) -> str:
    field = sap_fields.lookup(str(column))
    return f"{field.table}: {field.label}" if field else ""


def text(row: dict[str, Any] | None) -> str:
    """How a stored meaning is shown, e.g. 'MARA-VPSTA: Maintenance status of complete material (AI)'."""
    if not row or not row.get("meaning"):
        return ""
    tech, table = row.get("technical_name") or "", row.get("table_name") or ""
    where = f"{table}-{tech}" if table and tech else table or tech
    shown = f"{where}: {row['meaning']}" if where else row["meaning"]
    return f"{shown} (AI)" if row.get("source") == "ai" else shown     # an AI answer: worth a check (✎ to correct)


def load(columns: Iterable[str]) -> dict[str, dict[str, Any]]:
    """Stored rows for these columns, by key (unknown ones included, with an empty meaning)."""
    keys = sorted({key(c) for c in columns} - {""})
    if not keys:
        return {}
    try:
        with _conn() as conn, conn.cursor(cursor_factory=RealDictCursor) as cur:
            _ensure_table(cur)
            cur.execute("SELECT * FROM sap_field_meanings WHERE field_key = ANY(%s)", (keys,))
            return {r["field_key"]: dict(r) for r in cur.fetchall()}
    except Exception as exc:          # meanings are a help; a database problem must not stop a report
        logger.warning("field meanings not loaded: %s", exc)
        return {}


def meanings(columns: Iterable[str]) -> dict[str, str]:
    """Meaning shown for every column: the built-in dictionary first, then the stored table; '' when unknown."""
    columns = list(dict.fromkeys(str(c) for c in columns))
    stored = load(c for c in columns if not _builtin(c))
    return {c: _builtin(c) or text(stored.get(key(c))) for c in columns}


def missing(columns: Iterable[str]) -> list[str]:
    """Columns with no built-in meaning and not yet in the table (asked before = not missing, even if unknown)."""
    columns = [c for c in dict.fromkeys(str(c) for c in columns) if key(c) and not _builtin(c)]
    stored = load(columns)
    seen: set[str] = set()
    out = []
    for c in columns:
        if key(c) not in stored and key(c) not in seen:
            seen.add(key(c))
            out.append(c)
    return out


def _clean(value: Any, limit: int) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip()[:limit]


def parse(raw: str) -> list[dict[str, str]]:
    """The field list of an AI answer; raises when the answer is not usable, so the next provider is asked."""
    raw = raw.strip()
    if raw.startswith("```"):
        raw = raw.split("\n", 1)[1].rsplit("```", 1)[0]
    data = json.loads(raw)
    items = data.get("fields") if isinstance(data, dict) else data
    if not isinstance(items, list):
        raise ValueError("no field list in the answer")
    return [i for i in items if isinstance(i, dict) and i.get("column")]


def message(pairs: list[tuple[str, str]]) -> str:
    listed = "\n".join(f"- {column}  (sheet {sheet})" if sheet else f"- {column}" for column, sheet in pairs)
    return f"Headers:\n{listed}"


def save(rows: list[dict[str, Any]], source: str = "ai") -> int:
    """Store meanings; an AI answer never replaces one the user typed."""
    if not rows:
        return 0
    with _conn() as conn, conn.cursor() as cur:
        _ensure_table(cur)
        for r in rows:
            cur.execute(
                """INSERT INTO sap_field_meanings (field_key, column_name, technical_name, table_name, meaning, source)
                   VALUES (%s, %s, %s, %s, %s, %s)
                   ON CONFLICT (field_key) DO UPDATE SET column_name = EXCLUDED.column_name,
                       technical_name = EXCLUDED.technical_name, table_name = EXCLUDED.table_name,
                       meaning = EXCLUDED.meaning, source = EXCLUDED.source, updated_at = NOW()
                   WHERE sap_field_meanings.source <> 'user' OR EXCLUDED.source = 'user'""",
                (key(r["column"]), _clean(r["column"], 200), _clean(r.get("technical_name"), 30).upper(),
                 _clean(r.get("table") or r.get("table_name"), 30).upper(), _clean(r.get("meaning"), 200), source),
            )
        conn.commit()
    return len(rows)


def fill(pairs: list[tuple[str, str]], ask: Callable[[str, str], list[dict[str, str]]]) -> int:
    """Ask the AI about (column, sheet) pairs that have no meaning yet and store the answers.

    A column the AI does not know is stored with an empty meaning, so it is not asked again on every run.
    Returns how many columns got a meaning.
    """
    with _filling:
        return _fill(pairs, ask)


def _fill(pairs: list[tuple[str, str]], ask: Callable[[str, str], list[dict[str, str]]]) -> int:
    todo = {c for c in missing(c for c, _ in pairs)}
    pairs = [(c, s) for c, s in dict.fromkeys(pairs) if c in todo]
    first: dict[str, tuple[str, str]] = {}
    for c, s in pairs:
        first.setdefault(key(c), (c, s))       # a header on several sheets is asked once, with its first sheet
    pairs = list(first.values())[:MAX_PER_RUN]
    found = 0
    for start in range(0, len(pairs), BATCH):
        batch = pairs[start:start + BATCH]
        try:
            answers = ask(SYSTEM, message(batch))
        except Exception as exc:          # no AI now: try again after the next run
            logger.warning("field meanings not asked: %s", exc)
            return found
        by_key = {key(a["column"]): a for a in answers}
        rows = [{"column": c, **{k: v for k, v in by_key.get(key(c), {}).items() if k != "column"}} for c, _ in batch]
        save(rows)
        found += sum(bool(_clean(r.get("meaning"), 200)) for r in rows)
    return found


def set_user_meaning(column: str, meaning: str, table: str = "", technical_name: str = "") -> dict[str, Any]:
    """A meaning typed by the user; it is kept even when the AI is asked again."""
    if not key(column):
        raise ValueError("A field name is needed.")
    save([{"column": column, "meaning": meaning, "table": table, "technical_name": technical_name}], source="user")
    return load([column]).get(key(column), {})


def profile_pairs(profile: dict[str, Any]) -> list[tuple[str, str]]:
    """(column, sheet) of every column of a profiled file."""
    return [(str(c["name"]), str(s.get("name") or "")) for s in profile.get("sheets", []) for c in s.get("columns", [])
            if str(c.get("name") or "").strip()]


def list_all() -> list[dict[str, Any]]:
    with _conn() as conn, conn.cursor(cursor_factory=RealDictCursor) as cur:
        _ensure_table(cur)
        cur.execute("SELECT * FROM sap_field_meanings ORDER BY column_name")
        return [dict(r) for r in cur.fetchall()]
