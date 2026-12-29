"""A data tracker as an Excel workbook: an overview, then one sheet per tracker sheet with the header frozen, a
filter, dropdowns for status and list columns, status colours, dates and percents as Excel values."""

from __future__ import annotations

import io
import re
from collections import Counter
from datetime import date, datetime
from typing import Any

import xlsxwriter

_BLUE = "#0854A0"


def _sheet_title(name: str, used: set[str]) -> str:
    base = re.sub(r"[\[\]:*?/\\]", " ", name).strip()[:31] or "Sheet"
    out, n = base, 2
    while out.casefold() in used or out.casefold() == "overview":
        out, n = f"{base[:28]} {n}", n + 1
    used.add(out.casefold())
    return out


def _width(col: dict[str, Any], rows: list[dict[str, Any]]) -> float:
    if col.get("width"):
        return max(6.0, min(80.0, float(col["width"])))
    longest = max([len(str(r.get(col["key"]) or "")) for r in rows[:500]] + [len(col["name"])])
    return max(8.0, min(50.0, longest * 1.1 + 2))


def build(doc: dict[str, Any], project: str = "") -> bytes:
    buffer = io.BytesIO()
    book = xlsxwriter.Workbook(buffer, {"strings_to_numbers": False, "strings_to_urls": False,
                                        "strings_to_formulas": False})
    title = book.add_format({"bold": True, "font_size": 15, "font_color": _BLUE})
    head = book.add_format({"bold": True, "font_color": "white", "bg_color": _BLUE, "border": 1, "border_color": "#C9D3DF",
                            "text_wrap": True, "valign": "vcenter"})
    sub = book.add_format({"bold": True, "font_color": _BLUE, "font_size": 11})
    muted = book.add_format({"font_color": "#556B82", "text_wrap": True, "valign": "top"})
    cell = book.add_format({"valign": "top", "text_wrap": True, "border": 1, "border_color": "#E3E8EE"})
    num = book.add_format({"valign": "top", "border": 1, "border_color": "#E3E8EE", "num_format": "#,##0.##"})
    pct = book.add_format({"valign": "top", "border": 1, "border_color": "#E3E8EE", "num_format": "0%"})
    day = book.add_format({"valign": "top", "border": 1, "border_color": "#E3E8EE", "num_format": "yyyy-mm-dd"})
    bold = book.add_format({"bold": True})
    fills: dict[str, Any] = {}

    def fill(colour: str):
        if colour not in fills:
            fills[colour] = book.add_format({"bg_color": colour, "border": 1, "border_color": "#E3E8EE"})
        return fills[colour]

    # ── Overview ──
    ov = book.add_worksheet("Overview")
    ov.hide_gridlines(2)
    ov.set_column(0, 0, 28)
    ov.set_column(1, 1, 18)
    ov.set_column(2, 6, 16)
    ov.write(0, 0, doc["name"], title)
    r = 1
    ov.write(r, 0, f"Project: {project or '—'} · exported {datetime.now():%Y-%m-%d %H:%M} · version {doc.get('version', 0)}",
             muted)
    r += 1
    if doc.get("purpose"):
        ov.merge_range(r, 0, r, 6, doc["purpose"], muted)
        ov.set_row(r, 15 * min(8, 1 + len(doc["purpose"]) // 110))
        r += 1
    r += 1
    ov.write(r, 0, "Sheets", sub)
    r += 1
    used: set[str] = set()
    titles = [_sheet_title(s["name"], used) for s in doc["sheets"]]
    for s, t in zip(doc["sheets"], titles):
        ov.write_url(r, 0, f"internal:'{t}'!A1", string=s["name"])
        ov.write(r, 1, f"{len(s['rows'])} rows")
        status = next((c for c in s["columns"] if c["type"] == "status"), None)
        if status and s["rows"]:
            counts = Counter(str(row.get(status["key"]) or "(empty)") for row in s["rows"])
            order = [o["label"] for o in status["options"] if o["label"] in counts] + \
                    [k for k in counts if k not in {o["label"] for o in status["options"]}]
            colours = {o["label"]: o.get("color") for o in status["options"]}
            ov.write(r, 2, f"{status['name']}:", bold)
            for k, label in enumerate(order[:4]):
                text = f"{label}: {counts[label]}"
                ov.write(r, 3 + k, text, fill(colours[label]) if colours.get(label) else None)
        if s.get("description"):
            r += 1
            ov.write(r, 0, s["description"], muted)
        r += 1
    open_q = [q for q in doc.get("questions") or [] if q.get("status") == "open"]
    if open_q:
        r += 1
        ov.write(r, 0, "Open questions", sub)
        r += 1
        for q in open_q:
            ov.merge_range(r, 0, r, 6, f"• {q['question']}" + (f"  ({q['why']})" if q.get("why") else ""), muted)
            r += 1

    # ── One sheet per tracker sheet ──
    lists = None
    list_col = 0
    for s, t in zip(doc["sheets"], titles):
        ws = book.add_worksheet(t)
        cols, rows = s["columns"], s["rows"]
        for c, col in enumerate(cols):
            ws.write(0, c, col["name"], head)
            ws.set_column(c, c, _width(col, rows))
            if col.get("help"):
                ws.write_comment(0, c, col["help"], {"x_scale": 2})
        ws.set_row(0, 30)
        ws.freeze_panes(1, 1 if cols else 0)
        for i, row in enumerate(rows, start=1):
            for c, col in enumerate(cols):
                v = row.get(col["key"])
                if v in (None, ""):
                    ws.write_blank(i, c, None, cell)
                elif col["type"] == "number" and isinstance(v, (int, float)):
                    ws.write_number(i, c, v, num)
                elif col["type"] == "percent" and isinstance(v, (int, float)):
                    ws.write_number(i, c, v / 100.0, pct)
                elif col["type"] == "date" and re.fullmatch(r"\d{4}-\d\d-\d\d", str(v)):
                    ws.write_datetime(i, c, datetime.combine(date.fromisoformat(v), datetime.min.time()), day)
                elif col["type"] == "check":
                    ws.write_string(i, c, "Yes" if v is True else "No" if v is False else str(v), cell)
                else:
                    ws.write_string(i, c, str(v), cell)
        last = max(len(rows), 1) + 200                 # room to add rows in Excel, with the same dropdowns
        if cols:
            ws.autofilter(0, 0, max(len(rows), 1), len(cols) - 1)
        for c, col in enumerate(cols):
            labels = [o["label"] for o in col["options"]] if col["type"] in ("status", "choice") else \
                ["Yes", "No"] if col["type"] == "check" else []
            if labels:
                joined = ",".join(labels)
                if len(joined) <= 250 and "," not in "".join(labels):
                    source: Any = labels
                else:                                    # long lists go to a hidden sheet
                    if lists is None:
                        lists = book.add_worksheet("Lists")
                        lists.hide()
                    for k, label in enumerate(labels):
                        lists.write_string(k, list_col, label)
                    letter = xlsxwriter.utility.xl_col_to_name(list_col)
                    source = f"=Lists!${letter}$1:${letter}${len(labels)}"
                    list_col += 1
                ws.data_validation(1, c, last, c, {"validate": "list", "source": source, "error_type": "warning",
                                                   "error_message": "Not one of the values of this column."})
            for o in col["options"]:
                if o.get("color"):
                    ws.conditional_format(1, c, last, c, {"type": "cell", "criteria": "==",
                                                          "value": '"' + o["label"].replace('"', '""') + '"',
                                                          "format": book.add_format({"bg_color": o["color"]})})
    book.close()
    return buffer.getvalue()
