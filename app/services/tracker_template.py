"""Reading an old tracker or template (Excel or CSV) of another project, so it can be recreated: its sheets, header
row (also below a title and under a merged group header), columns with their dropdown lists, value types, colours
of status values and widths. The result is a list of tracker operations (see tracker.apply_ops)."""

from __future__ import annotations

import csv
import io
import re
from datetime import date, datetime
from typing import Any

from app.services import tracker as tk

_SCAN_ROWS = 25            # the header row is looked for in the first rows
_EXAMPLES = 6              # old rows shown to the LLM, per sheet
_KW_STATUS = re.compile(r"status|state|\brag\b|progress|stage|result|sign.?off|approval|outcome", re.I)
_KW_PERSON = re.compile(r"owner|responsible|lead|assign|contact|consultant|raised by|approver|analyst|\bby\b|\bspoc\b|"
                        r"accountable|reviewer", re.I)
_KW_DATE = re.compile(r"date|\bdue\b|deadline|\b(raised|created|closed|resolved|logged|updated|signed) on\b|\bstart|\bend\b|\bfinish|planned on|actual on|\beta\b|\bwhen\b", re.I)
_KW_PERCENT = re.compile(r"%|percent|completion|complete\b", re.I)
_KW_NUMBER = re.compile(r"count|records|\bno\.? of|number of|#|qty|quantity|volume|total|errors|\brows\b|sequence|seq\b",
                        re.I)


def read(content: bytes, filename: str) -> dict[str, Any]:
    lower = filename.lower()
    if lower.endswith((".xlsx", ".xlsm")):
        sheets, notes = _excel(content)
    elif lower.endswith((".csv", ".txt")):
        sheets, notes = _csv(content, filename), []
    else:
        raise ValueError("Upload the old tracker as .xlsx, .xlsm or .csv.")
    sheets = [s for s in sheets if s["columns"]][:tk.MAX_SHEETS]
    if not sheets:
        raise ValueError("No sheet with a header row was found in the template.")
    ops, colours, source_sheets = [], {}, []
    used: set[str] = set()
    for s in sheets:
        name = _sheet_name(s["name"], used)
        columns = []
        for c in s["columns"]:
            columns.append({"name": c["name"], "type": c["type"], "options": c["options"], "width": c["width"],
                            "help": c.get("help", "")})
            for label, colour in c["colours"].items():
                colours[(name, c["name"], label)] = colour
        ops.append({"op": "add_sheet", "sheet": name, "description": s["title"], "columns": columns})
        if s["rows"]:
            ops.append({"op": "add_rows", "sheet": name, "rows": s["rows"][:tk.MAX_ROWS]})
        source_sheets.append({"name": name, "title": s["title"], "rows": len(s["rows"]),
                              "examples": s["rows"][:_EXAMPLES]})
    return {"ops": ops, "colours": colours,
            "source": {"filename": filename, "sheets": source_sheets, "notes": notes}}


def _sheet_name(name: str, used: set[str]) -> str:
    base = re.sub(r"[\[\]:*?/\\]", " ", str(name)).strip()[:31] or "Sheet"
    out, n = base, 2
    while out.casefold() in used:
        out, n = f"{base[:28]} {n}", n + 1
    used.add(out.casefold())
    return out


# ── Excel ────────────────────────────────────────────────────────────────────────────────────────────────────

def _excel(content: bytes) -> tuple[list[dict[str, Any]], list[str]]:
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter

    book = load_workbook(io.BytesIO(content), data_only=True)
    sheets, notes = [], []
    for ws in book.worksheets:
        if ws.sheet_state != "visible":
            notes.append(f"hidden sheet {ws.title} left out (it usually holds dropdown lists)")
            continue
        header = _header_row(ws)
        if header is None:
            notes.append(f"sheet {ws.title} has no header row: left out")
            continue
        lists = _validation_lists(book, ws)
        group = _group_headers(ws, header)
        title = " ".join(str(ws.cell(r, c).value).strip() for r in range(1, header) for c in range(1, ws.max_column + 1)
                         if ws.cell(r, c).value not in (None, "") and (r, c) not in group["cells"])[:300]
        last = _last_row(ws, header)
        cols, names = [], set()
        for c in range(1, ws.max_column + 1):
            head = ws.cell(header, c).value
            if head in (None, ""):
                continue
            name = re.sub(r"\s+", " ", str(head)).strip()
            if c in group["over"]:
                name = f"{group['over'][c]} – {name}"
            base, n = name[:80], 2
            name = base
            while name.casefold() in names:
                name, n = f"{base} ({n})", n + 1
            names.add(name.casefold())
            cells = [ws.cell(r, c) for r in range(header + 1, last + 1)]
            letter = get_column_letter(c)
            width = ws.column_dimensions[letter].width if letter in ws.column_dimensions else 0
            cols.append({"index": c, "name": name, **_column_kind(name, cells, lists.get(c)), "width": float(width or 0)})
        rows = []
        for r in range(header + 1, last + 1):
            row = {}
            for col in cols:
                v = ws.cell(r, col["index"]).value
                if col["type"] == "percent" and isinstance(v, (int, float)) and col.get("fraction"):
                    v = round(v * 100, 2)
                if isinstance(v, datetime):
                    v = v.date().isoformat() if v.time() == datetime.min.time() else v.isoformat(sep=" ", timespec="minutes")
                elif isinstance(v, date):
                    v = v.isoformat()
                if v not in (None, ""):
                    row[col["name"]] = v
            if row:
                rows.append(row)
        sheets.append({"name": ws.title, "title": title, "columns": cols, "rows": rows})
    return sheets, notes


def _header_row(ws) -> int | None:
    """The first row with the most filled text cells (at least two) among the first rows."""
    best, best_n = None, 1
    for r in range(1, min(ws.max_row, _SCAN_ROWS) + 1):
        values = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        n = sum(1 for v in values if isinstance(v, str) and v.strip())
        if n > best_n:
            best, best_n = r, n
    return best


def _group_headers(ws, header: int) -> dict[str, Any]:
    """Merged cells right above the header ("Mock load 1" over "Planned | Actual"): their text prefixes the columns."""
    over: dict[int, str] = {}
    cells: set[tuple[int, int]] = set()
    for rng in ws.merged_cells.ranges:
        if rng.min_row == header - 1 and rng.max_row == header - 1 and rng.max_col > rng.min_col:
            text = ws.cell(rng.min_row, rng.min_col).value
            if text not in (None, ""):
                cells.add((rng.min_row, rng.min_col))
                for c in range(rng.min_col, rng.max_col + 1):
                    over[c] = re.sub(r"\s+", " ", str(text)).strip()
    return {"over": over, "cells": cells}


def _last_row(ws, header: int) -> int:
    last = header
    for r in range(ws.max_row, header, -1):
        if any(ws.cell(r, c).value not in (None, "") for c in range(1, ws.max_column + 1)):
            last = r
            break
    return min(last, header + tk.MAX_ROWS)


def _validation_lists(book, ws) -> dict[int, list[str]]:
    """Dropdown values of the columns that have a list validation."""
    out: dict[int, list[str]] = {}
    for dv in getattr(ws.data_validations, "dataValidation", []) or []:
        if dv.type != "list" or not dv.formula1:
            continue
        values = _list_values(book, ws, dv.formula1)
        if not values:
            continue
        for rng in dv.sqref.ranges:
            for c in range(rng.min_col, rng.max_col + 1):
                out.setdefault(c, values)
    return out


def _list_values(book, ws, formula: str) -> list[str]:
    f = formula.strip()
    if f.startswith('"') and f.endswith('"'):
        return [v.strip() for v in f[1:-1].split(",") if v.strip()]
    f = f.lstrip("=")
    target_ws, ref = ws, f
    if "!" not in f and f in getattr(book, "defined_names", {}):
        try:
            dest = list(book.defined_names[f].destinations)
            if dest:
                title, ref = dest[0]
                target_ws = book[title]
        except Exception:
            return []
    elif "!" in f:
        title, ref = f.rsplit("!", 1)
        title = title.strip("'")
        if title not in book.sheetnames:
            return []
        target_ws = book[title]
    try:
        cells = target_ws[ref.replace("$", "")]
    except (ValueError, KeyError):
        return []
    flat = [c for row in (cells if isinstance(cells, tuple) else ((cells,),)) for c in (row if isinstance(row, tuple) else (row,))]
    values = []
    for c in flat:
        v = c.value
        if v not in (None, "") and str(v).strip() not in values:
            values.append(str(v).strip())
    return values[:60]


def _fill(cell) -> str:
    try:
        fill = cell.fill
        if fill is None or fill.fill_type != "solid":
            return ""
        rgb = fill.fgColor.rgb if fill.fgColor is not None else None
    except AttributeError:
        return ""
    if not isinstance(rgb, str) or len(rgb) < 6:
        return ""
    rgb = rgb[-6:].upper()
    return "" if rgb in ("FFFFFF", "000000") else "#" + rgb


def _column_kind(name: str, cells: list, dropdown: list[str] | None) -> dict[str, Any]:
    values = [c.value for c in cells if c.value not in (None, "")]
    texts = [str(v).strip() for v in values if isinstance(v, str)]
    colours: dict[str, str] = {}
    for c in cells:
        if isinstance(c.value, str) and c.value.strip():
            colour = _fill(c)
            if colour:
                colours.setdefault(c.value.strip(), colour)
    statusy = bool(_KW_STATUS.search(name))
    if dropdown:
        seen = dropdown + [t for t in dict.fromkeys(texts) if t not in dropdown]
        return {"type": "status" if statusy or colours else "choice", "options": seen[:60], "colours": colours}
    if values and all(isinstance(v, (datetime, date)) for v in values):
        return {"type": "date", "options": [], "colours": {}}
    numbers = [v for v in values if isinstance(v, (int, float)) and not isinstance(v, bool)]
    if values and len(numbers) == len(values):
        percent_format = any("%" in (c.number_format or "") for c in cells if isinstance(c.value, (int, float)))
        if percent_format or _KW_PERCENT.search(name):
            fraction = percent_format or all(0 <= v <= 1 for v in numbers)
            return {"type": "percent", "options": [], "colours": {}, "fraction": fraction}
        return {"type": "number", "options": [], "colours": {}}
    distinct = list(dict.fromkeys(texts))
    if texts and len(texts) == len(values) and len(distinct) <= 12 and (statusy or (
            len(texts) >= 6 and len(distinct) * 2 <= len(texts))):
        if not _KW_PERSON.search(name):
            return {"type": "status" if statusy or colours else "choice", "options": distinct, "colours": colours}
    if _KW_PERSON.search(name):
        return {"type": "person", "options": [], "colours": {}}
    if not values:                       # an empty template: the header says what the column holds
        if statusy:
            return {"type": "status", "options": [], "colours": {}}
        if _KW_DATE.search(name):
            return {"type": "date", "options": [], "colours": {}}
        if _KW_PERCENT.search(name):
            return {"type": "percent", "options": [], "colours": {}, "fraction": False}
        if _KW_NUMBER.search(name):
            return {"type": "number", "options": [], "colours": {}}
    if values and _KW_DATE.search(name) and all(tk.coerce({"type": "date"}, v) and
                                                 re.fullmatch(r"\d{4}-\d\d-\d\d", str(tk.coerce({"type": "date"}, v)))
                                                 for v in values):
        return {"type": "date", "options": [], "colours": {}}
    return {"type": "text", "options": [], "colours": {}}


# ── CSV ──────────────────────────────────────────────────────────────────────────────────────────────────────

class _Cell:
    """Enough of an openpyxl cell for _column_kind."""
    __slots__ = ("value", "number_format", "fill")

    def __init__(self, value: Any):
        self.value, self.number_format, self.fill = value, "", None


def _csv(content: bytes, filename: str) -> list[dict[str, Any]]:
    text = content.decode("utf-8-sig", errors="replace")
    try:
        dialect = csv.Sniffer().sniff(text[:5000], delimiters=",;\t|")
        delimiter = dialect.delimiter
    except csv.Error:
        delimiter = ","
    rows = [r for r in csv.reader(io.StringIO(text), delimiter=delimiter)]
    rows = [r for r in rows if any(v.strip() for v in r)]
    if not rows:
        return []
    header = [re.sub(r"\s+", " ", h).strip() for h in rows[0]]
    data = rows[1:tk.MAX_ROWS + 1]
    cols, names = [], set()
    for i, h in enumerate(header):
        if not h or h.casefold() in names:
            continue
        names.add(h.casefold())
        cells = [_Cell(_number(r[i]) if i < len(r) else None) for r in data]
        cols.append({"index": i, "name": h[:80], **_column_kind(h, cells, None), "width": 0.0})
    out_rows = []
    for r in data:
        row = {c["name"]: r[c["index"]].strip() for c in cols if c["index"] < len(r) and r[c["index"]].strip()}
        if row:
            out_rows.append(row)
    name = re.sub(r"\.[^.]+$", "", filename.rsplit("/", 1)[-1].rsplit("\\", 1)[-1])[:31] or "Sheet"
    return [{"name": name, "title": "", "columns": cols, "rows": out_rows}]


def _number(v: str) -> Any:
    t = v.strip()
    if re.fullmatch(r"-?\d+(\.\d+)?", t):
        return float(t) if "." in t else int(t)
    return t or None
