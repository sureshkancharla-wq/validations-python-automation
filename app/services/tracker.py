"""Data trackers of a project: sheets (tabs) of typed columns and rows, built and changed with the help of an LLM.

A tracker is a JSON document:
    {"id", "project_id", "name", "purpose",
     "sheets": [{"id", "name", "description",
                 "columns": [{"key", "name", "type", "options": [{"label", "color"}], "width", "help"}],
                 "rows": [{"_id": "...", <column key>: value, ...}]}],
     "questions": [{"id", "question", "why", "choices": [...], "answer", "status": "open|answered|done"}],
     "log": [{"at", "by": "ai|user|template", "note"}],
     "source": {"filename", "sheets": [...]} | None,
     "version": int}

The LLM never rewrites the document: it answers with operations (add a column, add rows, change options, ...)
that are checked and applied here, so the user's own edits are kept and a bad answer can not break the tracker.
"""

from __future__ import annotations

import json
import logging
import re
import time
import uuid
from datetime import date, datetime
from typing import Any

from app.services import ai

logger = logging.getLogger(__name__)

TYPES = ("text", "number", "percent", "date", "status", "choice", "person", "check")
TYPE_TEXT = {"text": "Text", "number": "Number", "percent": "Percent (0-100)", "date": "Date",
             "status": "Status (coloured list)", "choice": "List of values", "person": "Person", "check": "Yes / No"}
MAX_SHEETS = 15
MAX_COLUMNS = 60
MAX_ROWS = 5_000
MAX_QUESTIONS = 6
_PROMPT_ROWS = 120                 # rows of a sheet shown to the LLM; more are summarized
_LOG_KEEP = 60

# Colours of usual status words (first match wins), so statuses are coloured even when nobody chose a colour.
_STATUS_COLOURS = [
    (r"block|fail|error|reject|overdue|critical|stuck|red\b|escalat", "#F8D7DA"),
    (r"hold|wait|pending|delay|risk|amber|partial|rework|clarif", "#FFE8C2"),
    (r"done|complet|closed|load(ed)?\b|signed|approved|reconcil|pass|ready|green\b|live|resolved|accepted", "#D4EDDA"),
    (r"progress|ongoing|started|running|build|test|valid|cleans|extract|map|review|wip|open", "#D6E9FA"),
    (r"not started|new|planned|to do|todo|draft|n/a|not applicable|backlog", "#ECEFF3"),
]


def new_id(n: int = 8) -> str:
    return uuid.uuid4().hex[:n]


def status_colour(label: str) -> str:
    low = str(label).lower()
    for pattern, colour in _STATUS_COLOURS:
        if re.search(pattern, low):
            return colour
    return "#EEF1F5"


def _colour(value: Any) -> str:
    v = str(value or "").strip()
    if re.fullmatch(r"#?[0-9A-Fa-f]{6}", v):
        return "#" + v.lstrip("#").upper()
    return ""


# ── The document ─────────────────────────────────────────────────────────────────────────────────────────────

def empty(project_id: str, name: str, purpose: str = "") -> dict[str, Any]:
    return {"id": new_id(12), "project_id": project_id or "", "name": (name or "").strip() or "Data tracker",
            "purpose": purpose.strip(), "sheets": [], "questions": [], "log": [], "source": None, "version": 0}


def log(doc: dict[str, Any], by: str, note: str) -> None:
    doc.setdefault("log", []).append({"at": datetime.now().isoformat(timespec="seconds"), "by": by, "note": note})
    del doc["log"][:-_LOG_KEEP]


def _find(items: list[dict[str, Any]], ref: Any, *fields: str) -> dict[str, Any] | None:
    """Item named or keyed `ref` (case-blind, spaces ignored)."""
    if ref is None:
        return None
    want = re.sub(r"\s+", " ", str(ref)).strip().casefold()
    for field in fields:
        for item in items:
            if re.sub(r"\s+", " ", str(item.get(field, ""))).strip().casefold() == want:
                return item
    return None


def sheet_of(doc: dict[str, Any], ref: Any) -> dict[str, Any] | None:
    sheets = doc["sheets"]
    found = _find(sheets, ref, "name", "id")
    if found is None and ref in (None, "") and len(sheets) == 1:
        return sheets[0]
    return found


def column_of(sheet: dict[str, Any], ref: Any) -> dict[str, Any] | None:
    return _find(sheet["columns"], ref, "name", "key")


def _options(raw: Any, keep: list[dict[str, str]] | None = None) -> list[dict[str, str]]:
    """Options as [{"label", "color"}] from a list of labels or of {"label", "color"}; known colours are kept."""
    known = {o["label"].casefold(): o.get("color", "") for o in keep or []}
    out, seen = [], set()
    for item in raw or []:
        label = str(item.get("label") if isinstance(item, dict) else item).strip()
        if not label or label.casefold() in seen:
            continue
        seen.add(label.casefold())
        colour = _colour(item.get("color")) if isinstance(item, dict) else ""
        out.append({"label": label[:80], "color": colour or known.get(label.casefold(), "")})
    return out[:60]


def make_column(name: str, ctype: str = "text", options: Any = None, help_text: str = "", width: float = 0) -> dict:
    ctype = ctype if ctype in TYPES else "text"
    col = {"key": new_id(6), "name": str(name).strip()[:80] or "Column", "type": ctype,
           "options": _options(options) if ctype in ("status", "choice") else [], "width": float(width or 0),
           "help": str(help_text or "").strip()[:300]}
    if ctype == "status":
        for o in col["options"]:
            o["color"] = o["color"] or status_colour(o["label"])
    return col


def _unique_name(sheet: dict[str, Any], name: str) -> str:
    names = {c["name"].casefold() for c in sheet["columns"]}
    base, n = name, 2
    while name.casefold() in names:
        name, n = f"{base} ({n})", n + 1
    return name


def coerce(col: dict[str, Any], value: Any) -> Any:
    """A cell value as the column's type stores it ("" / None when empty or not readable)."""
    if value is None or (isinstance(value, float) and value != value):
        return None
    t = col["type"]
    if t in ("number", "percent"):
        if isinstance(value, bool):
            return None
        if isinstance(value, (int, float)):
            n = float(value)
        else:
            text = str(value).strip().replace(",", "").replace("%", "")
            try:
                n = float(text)
            except ValueError:
                return None
        return int(n) if n.is_integer() else round(n, 4)
    if t == "date":
        if isinstance(value, datetime):
            return value.date().isoformat()
        if isinstance(value, date):
            return value.isoformat()
        text = str(value).strip()
        for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d", "%d %b %Y", "%d-%b-%Y", "%b %d, %Y",
                    "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M:%S"):
            try:
                return datetime.strptime(text, fmt).date().isoformat()
            except ValueError:
                pass
        return text or None                  # kept as typed ("TBD", "Q3"): the user decides
    if t == "check":
        if isinstance(value, bool):
            return value
        text = str(value).strip().lower()
        if text in ("y", "yes", "true", "x", "1", "done", "✓", "ja"):
            return True
        if text in ("n", "no", "false", "0", "", "-"):
            return False
        return None
    text = value.isoformat() if isinstance(value, (datetime, date)) else str(value)
    text = text.strip()
    if isinstance(value, float) and value.is_integer():
        text = str(int(value))
    if t in ("status", "choice") and text:
        hit = next((o["label"] for o in col["options"] if o["label"].casefold() == text.casefold()), None)
        if hit:
            return hit
        col["options"].append({"label": text[:80], "color": status_colour(text) if t == "status" else ""})
    return text or None


def _match(sheet: dict[str, Any], row: dict[str, Any], where: dict[str, Any]) -> bool:
    for ref, want in where.items():
        col = column_of(sheet, ref)
        if col is None:
            return False
        have = row.get(col["key"])
        if str("" if have is None else have).strip().casefold() != str("" if want is None else want).strip().casefold():
            return False
    return True


def _values(sheet: dict[str, Any], values: dict[str, Any], notes: list[str]) -> dict[str, Any]:
    out = {}
    for ref, v in (values or {}).items():
        col = column_of(sheet, ref)
        if col is None:
            notes.append(f"skipped value for unknown column '{ref}' in {sheet['name']}")
            continue
        out[col["key"]] = coerce(col, v)
    return out


def apply_ops(doc: dict[str, Any], ops: list[dict[str, Any]]) -> tuple[list[str], list[str]]:
    """Apply the operations an LLM (or the template reader) proposed. Returns (what was done, what was skipped)."""
    done: list[str] = []
    skipped: list[str] = []
    for op in ops or []:
        if not isinstance(op, dict):
            continue
        kind = str(op.get("op", "")).strip()
        try:
            note = _apply(doc, kind, op, skipped)
        except (KeyError, TypeError, ValueError) as exc:
            skipped.append(f"{kind}: {exc}")
            continue
        if note:
            done.append(note)
    return done, skipped


def _apply(doc: dict[str, Any], kind: str, op: dict[str, Any], skipped: list[str]) -> str:
    sheets = doc["sheets"]
    if kind == "add_sheet":
        name = str(op.get("sheet") or op.get("name") or "").strip()[:31]
        if not name:
            raise ValueError("sheet name missing")
        if sheet_of(doc, name):
            return ""
        if len(sheets) >= MAX_SHEETS:
            raise ValueError(f"at most {MAX_SHEETS} sheets")
        sheet = {"id": new_id(6), "name": name, "description": str(op.get("description") or "").strip()[:500],
                 "columns": [], "rows": []}
        for c in op.get("columns") or []:
            c = c if isinstance(c, dict) else {"name": c}
            if c.get("name") and not column_of(sheet, c["name"]):
                sheet["columns"].append(make_column(c["name"], c.get("type", "text"), c.get("options"),
                                                    c.get("help", ""), c.get("width", 0)))
        sheets.insert(_position(sheets, op.get("after")), sheet)
        return f"added sheet {name}" + (f" with {len(sheet['columns'])} columns" if sheet["columns"] else "")
    sheet = sheet_of(doc, op.get("sheet"))
    if sheet is None:
        raise ValueError(f"no sheet '{op.get('sheet')}'")
    if kind == "remove_sheet":
        sheets.remove(sheet)
        return f"removed sheet {sheet['name']}"
    if kind == "update_sheet":
        changes = []
        if op.get("to") or op.get("name"):
            new = str(op.get("to") or op.get("name")).strip()[:31]
            if new and new != sheet["name"] and not sheet_of(doc, new):
                changes.append(f"renamed to {new}")
                sheet["name"] = new
        if "description" in op:
            sheet["description"] = str(op.get("description") or "").strip()[:500]
            changes.append("new description")
        return f"sheet {sheet['name']}: {', '.join(changes)}" if changes else ""
    if kind == "add_column":
        name = str(op.get("name") or op.get("column") or "").strip()
        if not name:
            raise ValueError("column name missing")
        if column_of(sheet, name):
            return ""
        if len(sheet["columns"]) >= MAX_COLUMNS:
            raise ValueError(f"at most {MAX_COLUMNS} columns")
        col = make_column(name, op.get("type", "text"), op.get("options"), op.get("help", ""), op.get("width", 0))
        after = column_of(sheet, op.get("after")) if op.get("after") else None
        at = sheet["columns"].index(after) + 1 if after else len(sheet["columns"])
        if op.get("first"):
            at = 0
        sheet["columns"].insert(at, col)
        return f"{sheet['name']}: added column {col['name']} ({col['type']})"
    if kind == "update_column":
        col = column_of(sheet, op.get("column"))
        if col is None:
            raise ValueError(f"no column '{op.get('column')}' in {sheet['name']}")
        changes = []
        if op.get("name") and str(op["name"]).strip() != col["name"]:
            col["name"] = _unique_name(sheet, str(op["name"]).strip()[:80])
            changes.append(f"renamed to {col['name']}")
        if op.get("type") in TYPES and op["type"] != col["type"]:
            col["type"] = op["type"]
            if col["type"] not in ("status", "choice"):
                col["options"] = []
            for row in sheet["rows"]:
                if col["key"] in row:
                    row[col["key"]] = coerce(col, row[col["key"]])
            changes.append(f"type {col['type']}")
        if "options" in op and col["type"] in ("status", "choice"):
            col["options"] = _options(op["options"], col["options"])
            if col["type"] == "status":
                for o in col["options"]:
                    o["color"] = o["color"] or status_colour(o["label"])
            changes.append("options " + ", ".join(o["label"] for o in col["options"][:8]))
        if "help" in op:
            col["help"] = str(op.get("help") or "").strip()[:300]
            changes.append("help text")
        return f"{sheet['name']}: column {col['name']} — {', '.join(changes)}" if changes else ""
    if kind == "remove_column":
        col = column_of(sheet, op.get("column"))
        if col is None:
            return ""
        sheet["columns"].remove(col)
        for row in sheet["rows"]:
            row.pop(col["key"], None)
        return f"{sheet['name']}: removed column {col['name']}"
    if kind == "move_column":
        col = column_of(sheet, op.get("column"))
        if col is None:
            raise ValueError(f"no column '{op.get('column')}'")
        sheet["columns"].remove(col)
        after = column_of(sheet, op.get("after")) if op.get("after") else None
        sheet["columns"].insert(sheet["columns"].index(after) + 1 if after else 0, col)
        return f"{sheet['name']}: moved column {col['name']}"
    if kind == "add_rows":
        rows = [r for r in op.get("rows") or [] if isinstance(r, dict)]
        room = MAX_ROWS - len(sheet["rows"])
        added = 0
        for r in rows[:max(0, room)]:
            values = _values(sheet, r, skipped)
            if any(v not in (None, "", False) for v in values.values()):
                sheet["rows"].append({"_id": new_id(), **values})
                added += 1
        if len(rows) > room:
            skipped.append(f"{sheet['name']}: at most {MAX_ROWS} rows")
        return f"{sheet['name']}: added {added} row{'s' * (added != 1)}" if added else ""
    if kind == "update_rows":
        where = op.get("where") or {}
        if not isinstance(where, dict) or (not where and not op.get("all")):
            raise ValueError("update_rows needs 'where' (or 'all': true)")
        values = _values(sheet, op.get("set") or {}, skipped)
        hit = [r for r in sheet["rows"] if _match(sheet, r, where)]
        for r in hit:
            r.update(values)
        return f"{sheet['name']}: changed {len(hit)} row{'s' * (len(hit) != 1)}" if hit and values else ""
    if kind == "delete_rows":
        where = op.get("where") or {}
        if not isinstance(where, dict) or not where:
            raise ValueError("delete_rows needs 'where'")
        before = len(sheet["rows"])
        sheet["rows"] = [r for r in sheet["rows"] if not _match(sheet, r, where)]
        gone = before - len(sheet["rows"])
        return f"{sheet['name']}: removed {gone} row{'s' * (gone != 1)}" if gone else ""
    raise ValueError(f"unknown operation '{kind}'")


def _position(sheets: list[dict[str, Any]], after: Any) -> int:
    ref = _find(sheets, after, "name", "id") if after else None
    return sheets.index(ref) + 1 if ref else len(sheets)


def clean(doc: dict[str, Any]) -> dict[str, Any]:
    """A document sent by the page, checked: known types, unique keys, values stored as their column's type."""
    out = {k: doc.get(k) for k in ("id", "project_id", "name", "purpose", "questions", "log", "source", "version")}
    out["name"] = str(out.get("name") or "Data tracker").strip()[:120]
    out["purpose"] = str(out.get("purpose") or "").strip()[:2000]
    out["questions"] = [q for q in out.get("questions") or [] if isinstance(q, dict) and q.get("question")]
    out["log"] = list(out.get("log") or [])[-_LOG_KEEP:]
    out["sheets"] = []
    for s in (doc.get("sheets") or [])[:MAX_SHEETS]:
        sheet = {"id": str(s.get("id") or new_id(6)), "name": str(s.get("name") or "Sheet").strip()[:31],
                 "description": str(s.get("description") or "")[:500], "columns": [], "rows": []}
        keys = set()
        for c in (s.get("columns") or [])[:MAX_COLUMNS]:
            ctype = c.get("type") if c.get("type") in TYPES else "text"
            key = str(c.get("key") or new_id(6))
            if key in keys or key == "_id":
                key = new_id(6)
            keys.add(key)
            sheet["columns"].append({"key": key, "name": str(c.get("name") or "Column").strip()[:80], "type": ctype,
                                     "options": _options(c.get("options")) if ctype in ("status", "choice") else [],
                                     "width": float(c.get("width") or 0), "help": str(c.get("help") or "")[:300]})
        for r in (s.get("rows") or [])[:MAX_ROWS]:
            row = {"_id": str(r.get("_id") or new_id())}
            for col in sheet["columns"]:
                if col["key"] in r:
                    row[col["key"]] = coerce(col, r[col["key"]])
            sheet["rows"].append(row)
        out["sheets"].append(sheet)
    return out


# ── Asking the LLM ───────────────────────────────────────────────────────────────────────────────────────────

SYSTEM = """You are a senior SAP data-migration lead who builds and maintains project DATA TRACKERS (the workbook a
migration team uses to follow every data object through extraction, cleansing, mapping, validation, mock loads,
cutover and sign-off, plus issues, decisions and contacts).

A tracker has sheets (tabs). A sheet has typed columns and rows. Column types:
  text, number, percent (0-100), date (YYYY-MM-DD), status (coloured list), choice (list of values),
  person (a name), check (yes/no).

You never rewrite the tracker. You answer with OPERATIONS that are applied to it, and with QUESTIONS for the user.
Answer with ONE JSON object only, no markdown:
{
  "summary": "one or two sentences: what you changed and why",
  "ops": [ ... ],
  "questions": [{"question": "...", "why": "what it changes in the tracker", "choices": ["...", "..."]}]
}

Operations (sheet and column are referenced by their names):
  {"op":"add_sheet","sheet":"Objects","description":"...","after":"<sheet or omit>",
   "columns":[{"name":"Status","type":"status","options":["Not started","In progress","Done"],"help":"..."}]}
  {"op":"update_sheet","sheet":"Objects","to":"<new name>","description":"..."}
  {"op":"remove_sheet","sheet":"..."}
  {"op":"add_column","sheet":"...","name":"...","type":"...","options":[...],"after":"<column or omit>","help":"..."}
  {"op":"update_column","sheet":"...","column":"...","name":"<new name>","type":"...","options":[...],"help":"..."}
  {"op":"remove_column","sheet":"...","column":"..."}
  {"op":"move_column","sheet":"...","column":"...","after":"<column, or omit for first>"}
  {"op":"add_rows","sheet":"...","rows":[{"<column>":"value", ...}]}
  {"op":"update_rows","sheet":"...","where":{"<column>":"value"},"set":{"<column>":"value"}}
  {"op":"delete_rows","sheet":"...","where":{"<column>":"value"}}
Options may carry a colour: {"label":"Blocked","color":"#F8D7DA"}.

Rules:
- Keep what the user built or edited. Change only what the request, the answers or the template call for.
- When a template of an old project is given, RECREATE IT SIMILARLY: the same sheets, column order, column names,
  dropdown values and level of detail. Adapt only what belongs to the old project (its name, object list, dates,
  people): remove or replace it with what fits the new project. Do not copy old people, dates or counts.
- Rows: add rows only for things you know (the objects or items the user named, or the standard SAP objects of the
  scope the user gave). Leave cells you do not know empty: never invent people, dates, record counts or results.
- Use SAP terms (customer master KNA1/KNB1/KNVV, business partner BUT000, vendor LFA1, material MARA/MARC/MBEW,
  open items, GL balances, Migration Cockpit / LTMC, LSMW, BAPI, mock load 1/2/3, dress rehearsal, cutover,
  reconciliation, sign-off) where they help, but match the user's own words.
- Status columns get options in workflow order. Prefer one status column per stage over free text.
- QUESTIONS: ask only what you cannot decide yourself and what changes the tracker (scope, number of mock loads,
  go-live date, teams or owners, the systems involved, which template sheets to keep). At most 6, short, each with
  typical choices when there are some. Never ask again what the user already answered. No questions when nothing
  is unclear: "questions": [].
"""


def describe(doc: dict[str, Any], max_rows: int = _PROMPT_ROWS) -> str:
    """The tracker as compact text for the LLM."""
    if not doc["sheets"]:
        return "(the tracker is empty)"
    parts = []
    for s in doc["sheets"]:
        lines = [f'SHEET "{s["name"]}"' + (f' — {s["description"]}' if s.get("description") else "")]
        for i, c in enumerate(s["columns"], 1):
            extra = (": " + " | ".join(o["label"] for o in c["options"])) if c["options"] else ""
            lines.append(f"  {i}. {c['name']} ({c['type']}{extra})" + (f" — {c['help']}" if c.get("help") else ""))
        rows = s["rows"]
        if rows:
            lines.append(f"  rows ({len(rows)}" + (f", first {max_rows} shown" if len(rows) > max_rows else "") + "):")
            for r in rows[:max_rows]:
                cells = [f"{c['name']}={_short(r.get(c['key']))}" for c in s["columns"] if r.get(c["key"]) not in (None, "")]
                lines.append("   - " + "; ".join(cells))
        else:
            lines.append("  (no rows)")
        parts.append("\n".join(lines))
    return "\n\n".join(parts)


def _short(v: Any) -> str:
    text = "yes" if v is True else "no" if v is False else str(v)
    return text if len(text) <= 60 else text[:57] + "…"


def _answer(raw: str) -> dict[str, Any]:
    text = ai.strip_fences(raw)
    start, end = text.find("{"), text.rfind("}")
    if start < 0 or end <= start:
        raise ValueError("no JSON object in the answer")
    data = json.loads(text[start:end + 1])
    if not isinstance(data, dict) or not isinstance(data.get("ops", []), list):
        raise ValueError("the answer has no list of operations")
    return data


def ask_ai(user_message: str) -> dict[str, Any]:
    return ai.complete(SYSTEM, user_message, temperature=0.2, max_tokens=16_000, json_output=True, accept=_answer)


def _template_text(source: dict[str, Any] | None) -> str:
    if not source:
        return ""
    lines = [f'OLD TEMPLATE "{source.get("filename", "")}" (already recreated below; examples of its old rows):']
    for s in source.get("sheets") or []:
        lines.append(f'  sheet "{s["name"]}": {s.get("rows", 0)} rows in the old file'
                     + (f'; title "{s["title"]}"' if s.get("title") else ""))
        for ex in s.get("examples") or []:
            lines.append("   e.g. " + "; ".join(f"{k}={_short(v)}" for k, v in ex.items() if v not in (None, "")))
    for note in source.get("notes") or []:
        lines.append(f"  note: {note}")
    return "\n".join(lines)


def _questions_text(doc: dict[str, Any]) -> str:
    answered = [q for q in doc.get("questions") or [] if q.get("answer")]
    done = [q for q in answered if q.get("status") == "done"]
    new = [q for q in answered if q.get("status") != "done"]
    lines = []
    if new:
        lines.append("THE USER ANSWERED YOUR QUESTIONS (apply these answers now):")
        lines += [f"  Q: {q['question']}\n  A: {q['answer']}" for q in new]
    if done:
        lines.append("Earlier answers (already applied, do not ask again):")
        lines += [f"  Q: {q['question']} A: {q['answer']}" for q in done[-20:]]
    still = [q["question"] for q in doc.get("questions") or [] if q.get("status") == "open" and not q.get("answer")]
    if still:
        lines.append("Questions still open (do not repeat them): " + " / ".join(still))
    return "\n".join(lines)


def build_message(doc: dict[str, Any], project: str, instruction: str, creating: bool) -> str:
    parts = [f"TODAY: {date.today().isoformat()}", f"PROJECT: {project or '(no name)'}", f'TRACKER: "{doc["name"]}"']
    if doc.get("purpose"):
        parts.append(f"WHAT THE USER WANTS TO TRACK:\n{doc['purpose']}")
    template = _template_text(doc.get("source"))
    if template:
        parts.append(template)
    parts.append("CURRENT TRACKER:\n" + describe(doc))
    qa = _questions_text(doc)
    if qa:
        parts.append(qa)
    if creating:
        task = ("TASK: the old template is recreated above. Adapt it to this project as the rules say, and ask what is "
                "unclear." if doc.get("source") else
                "TASK: build the tracker from scratch: the sheets, columns and the rows you know. Ask what is unclear.")
    else:
        task = "TASK: change the tracker as asked" + (f":\n{instruction}" if instruction else " by the answers above.")
    parts.append(task)
    return "\n\n".join(parts)


def merge_questions(doc: dict[str, Any], new: list[Any]) -> int:
    """Answered questions are done; new ones are added (at most MAX_QUESTIONS open). Returns how many were added."""
    qs = doc.setdefault("questions", [])
    for q in qs:
        if q.get("answer"):
            q["status"] = "done"
    known = {re.sub(r"\W+", " ", q["question"]).strip().casefold() for q in qs}
    open_now = sum(1 for q in qs if q.get("status") == "open")
    added = 0
    for item in new or []:
        if isinstance(item, str):
            item = {"question": item}
        if not isinstance(item, dict) or not str(item.get("question") or "").strip():
            continue
        text = str(item["question"]).strip()[:400]
        norm = re.sub(r"\W+", " ", text).strip().casefold()
        if norm in known or open_now >= MAX_QUESTIONS:
            continue
        known.add(norm)
        choices = [str(c).strip()[:120] for c in item.get("choices") or [] if str(c).strip()][:8]
        qs.append({"id": new_id(6), "question": text, "why": str(item.get("why") or "").strip()[:300],
                   "choices": choices, "answer": "", "status": "open"})
        open_now += 1
        added += 1
    del qs[:-40]
    return added


def run_ai(doc: dict[str, Any], project: str, instruction: str = "", creating: bool = False) -> dict[str, Any]:
    """Ask the LLM, apply its operations and questions to `doc` (in place). Returns what happened."""
    message = build_message(doc, project, instruction, creating)
    answer = ask_ai(message)
    done, skipped = apply_ops(doc, answer.get("ops") or [])
    added = merge_questions(doc, answer.get("questions") or [])
    summary = str(answer.get("summary") or "").strip()[:600] or ("; ".join(done[:6]) if done else "No change needed.")
    log(doc, "ai", summary)
    if skipped:
        logger.info("tracker %s: skipped operations: %s", doc.get("id"), skipped[:10])
    return {"summary": summary, "changes": done, "skipped": skipped, "questions_added": added}


# ── Without an LLM ───────────────────────────────────────────────────────────────────────────────────────────

_STAGE = ["Not started", "In progress", "Done", "Blocked", "Not applicable"]


def default_ops() -> list[dict[str, Any]]:
    """A standard SAP data-migration tracker, used when no LLM is available."""
    st = lambda name, opts=_STAGE: {"name": name, "type": "status", "options": opts}
    return [
        {"op": "add_sheet", "sheet": "Objects", "description": "Every migration object, its owners and its progress.",
         "columns": [{"name": "Object", "type": "text", "help": "e.g. Customer master"},
                     {"name": "SAP tables / BP role", "type": "text"},
                     {"name": "Source system", "type": "text"},
                     {"name": "Load tool", "type": "choice",
                      "options": ["Migration Cockpit", "LSMW", "BAPI / IDoc", "Custom program", "Manual"]},
                     {"name": "Load sequence", "type": "number"},
                     {"name": "Functional owner", "type": "person"}, {"name": "Data owner", "type": "person"},
                     st("Extraction"), st("Cleansing"), st("Mapping"), st("Validation"),
                     st("Mock load 1"), st("Mock load 2"), st("Cutover load"),
                     {"name": "Records in scope", "type": "number"}, {"name": "Records loaded", "type": "number"},
                     {"name": "% complete", "type": "percent"}, {"name": "Target date", "type": "date"},
                     st("Sign-off", ["Not started", "Pending", "Signed off", "Rejected"]),
                     {"name": "Comments", "type": "text"}]},
        {"op": "add_sheet", "sheet": "Issues", "description": "Data issues and defects found along the way.",
         "columns": [{"name": "ID", "type": "text"}, {"name": "Object", "type": "text"},
                     {"name": "Issue", "type": "text"},
                     {"name": "Severity", "type": "status",
                      "options": [{"label": "Critical", "color": "#F8D7DA"}, {"label": "High", "color": "#FFE8C2"},
                                  {"label": "Medium", "color": "#FFF6CC"}, {"label": "Low", "color": "#ECEFF3"}]},
                     {"name": "Raised by", "type": "person"}, {"name": "Owner", "type": "person"},
                     {"name": "Raised on", "type": "date"}, {"name": "Due date", "type": "date"},
                     st("Status", ["Open", "In progress", "Waiting for business", "Resolved", "Closed"]),
                     {"name": "Resolution", "type": "text"}]},
        {"op": "add_sheet", "sheet": "Load cycles", "description": "Each mock load and the cutover, per object.",
         "columns": [{"name": "Cycle", "type": "choice", "options": ["Mock 1", "Mock 2", "Mock 3", "Dress rehearsal",
                                                                     "Cutover"]},
                     {"name": "Object", "type": "text"}, {"name": "Planned date", "type": "date"},
                     {"name": "Actual date", "type": "date"}, {"name": "Records extracted", "type": "number"},
                     {"name": "Records loaded", "type": "number"}, {"name": "Errors", "type": "number"},
                     st("Status", ["Planned", "Running", "Loaded", "Loaded with errors", "Failed"]),
                     {"name": "Reconciled", "type": "check"}, {"name": "Comments", "type": "text"}]},
    ]


def default_questions() -> list[dict[str, Any]]:
    return [
        {"question": "Which data objects are in scope?", "why": "They become the rows of the Objects sheet.",
         "choices": ["Customers", "Vendors", "Materials", "Open items", "GL balances", "Fixed assets"]},
        {"question": "How many mock loads are planned before cutover?", "why": "One status column per load.",
         "choices": ["1", "2", "3"]},
        {"question": "What are the source and target systems?", "why": "Fills the Source system column.",
         "choices": ["SAP ECC → S/4HANA", "Legacy → S/4HANA"]},
    ]


# ── A whole tracker ──────────────────────────────────────────────────────────────────────────────────────────

def create(project_id: str, project: str, name: str, purpose: str, template: dict[str, Any] | None,
           keep_rows: bool, use_ai: bool = True) -> tuple[dict[str, Any], dict[str, Any]]:
    """A new tracker: the old template recreated (when given), then built or adapted by the LLM.
    Returns (document, what happened)."""
    doc = empty(project_id, name, purpose)
    outcome: dict[str, Any] = {"summary": "", "changes": [], "ai": False, "notice": ""}
    if template:
        ops = template["ops"] if keep_rows else [o for o in template["ops"] if o["op"] != "add_rows"]
        done, _skipped = apply_ops(doc, ops)
        for sheet in doc["sheets"]:          # the template's own colours of status values
            for col in sheet["columns"]:
                for o in col["options"]:
                    o["color"] = template["colours"].get((sheet["name"], col["name"], o["label"]), "") or o["color"]
        doc["source"] = template["source"]
        rows = sum(len(s["rows"]) for s in doc["sheets"])
        log(doc, "template", f"Recreated {template['source']['filename']}: {len(doc['sheets'])} sheets"
                             + (f", {rows} rows kept" if keep_rows else ", without its old rows"))
        outcome["changes"] = done
    if use_ai and (purpose.strip() or template):
        try:
            result = run_ai(doc, project, creating=True)
            outcome.update(result, ai=True)
        except ai.AIUnavailable as exc:
            outcome["notice"] = f"The AI assistant is not available ({exc})."
    if not doc["sheets"]:                    # no template and no AI answer: the standard migration tracker
        apply_ops(doc, default_ops())
        merge_questions(doc, default_questions())
        log(doc, "template", "Standard SAP data-migration tracker")
        outcome["notice"] = (outcome["notice"] + " " if outcome["notice"] else "") + \
            "Started from the standard SAP data-migration tracker."
    elif template and not outcome["ai"] and not outcome["notice"]:
        outcome["notice"] = "Recreated the template as it is."
    doc["created"] = time.time()
    return doc, outcome


def answer_questions(doc: dict[str, Any], answers: dict[str, str]) -> int:
    n = 0
    for q in doc.get("questions") or []:
        a = str(answers.get(q["id"], "") or "").strip()
        if a and q.get("status") != "done":
            q["answer"], q["status"] = a[:1000], "answered"
            n += 1
    return n
