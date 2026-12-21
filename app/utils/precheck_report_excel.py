"""Excel sheets for material pre-checks and SAP rule results."""

from __future__ import annotations

import io
from typing import Any, Iterable

import xlsxwriter
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.worksheet import Worksheet

from app.utils.rules_excel import (
    _BRAND, _MUTED, _apply_severity, _page_setup, _safe_sheet_name, _style_body_cell, _write_header, _write_title,
)

_HEADER_ROW = 4
_MAX_ROWS = 1_048_576 - _HEADER_ROW   # Excel's row limit
MAX_ROWS_PER_CHECK = 5_000            # rows per check in the full report; the per-check export has all
_STATUS = {
    "failed": ("Failed", "FBE8EB", "B00020"), "passed": ("Passed", "E6F4EC", "107E3E"),
    "not_run": ("Not run", "EEF2F7", "556B82"), "info": ("Count", "E8F1FB", "0854A0"),
}
_FIELD_LABELS = [("MAKTX", "Description"), ("REVLV", "Revision"), ("MTART", "Material Type"),
                 ("MEINS", "Base Unit"), ("MATKL", "Material Group"), ("PRDHA", "Product Hierarchy")]
_RECORD_HEADERS = [("Check ID", 14), ("Check", 46), ("Field", 18), ("Severity", 11), ("Sheet", 16), ("Row", 9),
                   ("Material / Key", 24), ("Material Type", 14), ("Value", 42), ("Detail", 60)]

Column = tuple[str, int, bool]  # header, width, centered


def clean_text(value: Any) -> Any:
    """Remove control characters Excel files cannot contain."""
    return ILLEGAL_CHARACTERS_RE.sub("\ufffd", value)[:32767] if isinstance(value, str) else value


def _put(ws: Worksheet, row: int, col: int, value: Any):
    cell = ws.cell(row=row, column=col, value=clean_text(value))
    if isinstance(value, str) and cell.data_type != "s":
        cell.data_type = "s"  # source text such as "=1+1" or "#N/A" stays text, never a formula
    return cell


def _table(ws: Worksheet, title: str, subtitle: str, columns: list[Column], rows: Iterable[list[Any]],
           freeze: int, empty: str, styled: bool = True) -> int:
    _write_title(ws, title, clean_text(subtitle), len(columns))
    _write_header(ws, _HEADER_ROW, [c[0] for c in columns], [c[1] for c in columns])
    n = 0
    for n, values in enumerate(rows, start=1):
        for col, (value, (_, _, centered)) in enumerate(zip(values, columns), start=1):
            cell = _put(ws, _HEADER_ROW + n, col, value)
            if styled:
                _style_body_cell(cell, n % 2 == 0, centered)
    if not n:
        ws.cell(row=_HEADER_ROW + 1, column=1, value=empty).font = Font(italic=True, color=_MUTED)
    ws.auto_filter.ref = f"A{_HEADER_ROW}:{get_column_letter(len(columns))}{_HEADER_ROW + max(n, 1)}"
    ws.freeze_panes = ws.cell(row=_HEADER_ROW + 1, column=freeze)
    _page_setup(ws, _HEADER_ROW)
    return n


def _types_text(result: dict[str, Any]) -> str:
    return "\n".join(f"{t['type']}: {t['errors']:,} of {t['total']:,}" for t in result["by_type"] if t["errors"])


def _link(cell, sheet: str, row: int) -> None:
    cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'{sheet}'!A{row}")
    cell.font = Font(name="Calibri", size=10, color=_BRAND, underline="single", bold=True)


def _results_sheet(ws: Worksheet, title: str, subtitle: str, results: list[dict[str, Any]],
                   first_rows: dict[str, tuple[str, int]], is_rules: bool) -> None:
    columns: list[Column] = [
        ("S.No", 7, True), ("Status", 11, True), ("Check ID", 14, True), ("Domain" if is_rules else "Area", 24, False),
        ("Field", 18, False), ("Check", 46, False), ("SAP Rules Link", 18, True), ("Severity", 11, True), ("Sheet", 14, False),
        ("Total Records", 12, True), ("Unique Values", 12, True), ("Error Count", 12, True), ("Error %", 10, True),
        ("Errors by Material Type", 32, False), ("Note", 44, False),
    ]
    if is_rules:
        columns.append(("Condition", 50, False))

    def values(i: int, r: dict[str, Any]) -> list[Any]:
        ran = r["status"] != "not_run"
        out = [i, _STATUS[r["status"]][0], r["id"], r["group"], r["field"], r["name"],
               ("Open rule" if is_rules else "Open field rules") if r.get("rule_ref") else "", r["severity"].title(), r["sheet"],
               r["total"] if ran else None, r["unique"] if ran else None, r["error_count"] if ran else None,
               r["error_count"] / r["total"] if ran and r["total"] else None, _types_text(r),
               r["reason"] or (r["fix"] if r["status"] == "failed" else "")]
        if r["error_count"] > MAX_ROWS_PER_CHECK:
            out[-1] = (f"{out[-1]}\n" if out[-1] else "") + f"First {MAX_ROWS_PER_CHECK:,} records listed; download all from the screen."
        return out + [r["condition"]] if is_rules else out

    _table(ws, title, subtitle, columns, (values(i, r) for i, r in enumerate(results, start=1)), 7, "No checks in this run.")
    for n, r in enumerate(results, start=_HEADER_ROW + 1):
        _, fill, font = _STATUS[r["status"]]
        status = ws.cell(row=n, column=2)
        status.fill, status.font = PatternFill("solid", fgColor=fill), Font(name="Calibri", size=10, bold=True, color=font)
        if r.get("rule_ref"):
            link = ws.cell(row=n, column=7)
            link.hyperlink = r["rule_ref"]
            link.font = Font(name="Calibri", size=10, color=_BRAND, underline="single")
        _apply_severity(ws.cell(row=n, column=8), r["severity"])
        ws.cell(row=n, column=13).number_format = "0.0%"
        if r["key"] in first_rows:
            _link(ws.cell(row=n, column=12), *first_rows[r["key"]])


def _plan_records(failing: list[dict[str, Any]], used: set[str]) -> tuple[list[tuple[str, list]], dict[str, tuple[str, int]]]:
    """Split failing rows into worksheets and note where each check starts (for the links)."""
    parts, first_rows = [], {}
    for start in range(0, len(failing), _MAX_ROWS):
        name = _safe_sheet_name("Failing Records", used)
        part = failing[start:start + _MAX_ROWS]
        for offset, rec in enumerate(part, start=_HEADER_ROW + 1):
            first_rows.setdefault(rec["check_key"], (name, offset))
        parts.append((name, part))
    return parts, first_rows


def _records_sheet(ws: Worksheet, title: str, subtitle: str, records: list[dict[str, Any]],
                   checks: dict[str, dict[str, Any]]) -> None:
    """Plain rows without per-cell styling: these sheets can hold hundreds of thousands of rows."""
    _write_title(ws, title, clean_text(subtitle), len(_RECORD_HEADERS))
    _write_header(ws, _HEADER_ROW, [h for h, _ in _RECORD_HEADERS], [w for _, w in _RECORD_HEADERS])
    for n, rec in enumerate(records, start=_HEADER_ROW + 1):
        for col, value in enumerate(_record_row(checks[rec["check_key"]], rec), start=1):
            _put(ws, n, col, value)
    ws.auto_filter.ref = f"A{_HEADER_ROW}:{get_column_letter(len(_RECORD_HEADERS))}{_HEADER_ROW + max(len(records), 1)}"
    ws.freeze_panes = ws.cell(row=_HEADER_ROW + 1, column=3)
    _page_setup(ws, _HEADER_ROW)


def add_precheck_sheets(wb: Workbook, run: dict[str, Any], failing: list[dict[str, Any]],
                        filename: str, used: set[str]) -> None:
    results = run["results"]
    checks = [r for r in results if r["source"] == "precheck"]
    rules = [r for r in results if r["source"] == "rule"]
    order = {"failed": 0, "not_run": 1, "passed": 2}
    rules = sorted(rules, key=lambda r: (order[r["status"]], r["group"], r["id"]))
    record_parts, first_rows = _plan_records(failing, used)
    file_info = f"File: {filename}   |   Run: {str(run['created_at'])[:16].replace('T', ' ')}"

    def add(name: str) -> Worksheet:
        return wb.create_sheet(_safe_sheet_name(name, used))

    def status_text(rs: list[dict[str, Any]]) -> str:
        n = {s: sum(r["status"] == s for r in rs) for s in _STATUS}
        text = f"Failed: {n['failed']}   |   Passed: {n['passed']}   |   Not run: {n['not_run']}"
        return f"{file_info}   |   {text}   |   Click an error count to see its records"

    if checks:
        _results_sheet(add("Material Pre-checks"), "Material Master Pre-checks", status_text(checks), checks,
                       first_rows, False)

        type_rows = ([r["id"], r["name"], r["field"], t["type"], t["total"], t["errors"], t["errors"] / t["total"]]
                     for r in checks if r["kind"] == "check" for t in r["by_type"])
        ws = add("By Material Type")
        n = _table(ws, "Check Results by Material Type", file_info,
                   [("Check ID", 14, True), ("Check", 50, False), ("Field", 26, False), ("Material Type", 16, True),
                    ("Records", 12, True), ("Errors", 12, True), ("Error %", 10, True)], type_rows, 3, "No results.")
        for row in range(_HEADER_ROW + 1, _HEADER_ROW + 1 + n):
            ws.cell(row=row, column=7).number_format = "0.0%"

        count_rows = ([r["id"], r["name"], r["field"], b["value"], t, n_type, b["count"],
                       b["count"] / r["total"] if r["total"] else None, b.get("duplicates")]
                      for r in checks if r["kind"] == "count" and r["status"] != "not_run"
                      for b in r["breakdown"] for t, n_type in b["by_type"].items())
        ws = add("Patterns & Counts")
        n = _table(ws, "Patterns and Counts by Material Type", file_info,
                   [("Check ID", 14, True), ("Count", 46, False), ("Field", 16, False), ("Value / Pattern", 34, False),
                    ("Material Type", 16, True), ("Records", 12, True), ("Total for Value", 14, True),
                    ("% of All Records", 12, True), ("Duplicates in Pattern", 14, True)], count_rows, 5, "No counts.")
        for row in range(_HEADER_ROW + 1, _HEADER_ROW + 1 + n):
            ws.cell(row=row, column=8).number_format = "0.0%"

        group_rows = ([g["check_id"], g["check"], g["key"], g["count"],
                       ", ".join(map(str, g["rows"])) + (" …" if g["rows_truncated"] else ""),
                       *(g["compared"][f] for f, _ in _FIELD_LABELS)] for g in run.get("dup_groups") or [])
        _table(add("Duplicate Groups"), "Duplicate Material Groups — What Differs", file_info,
               [("Check ID", 14, True), ("Check", 44, False), ("Shared Key", 40, False), ("Rows", 9, True),
                ("Row Numbers", 26, False), *((label, 26, False) for _, label in _FIELD_LABELS)],
               group_rows, 4, "No duplicate materials found.", styled=False)
    if rules:
        _results_sheet(add("SAP Rules"), "SAP Rules — Results", status_text(rules), rules, first_rows, True)
    by_key = {r["key"]: r for r in results}
    for name, part in record_parts:
        _records_sheet(wb.create_sheet(name), "Failing Records", f"{file_info}   |   Up to {MAX_ROWS_PER_CHECK:,} records per check", part, by_key)


def build_records_workbook(result: dict[str, Any], bucket: str, records: list[dict[str, Any]]) -> bytes:
    """Standalone export of the rows behind one check; written row by row so any size fits in memory."""
    buf = io.BytesIO()
    book = xlsxwriter.Workbook(buf, {"constant_memory": True, "strings_to_formulas": False, "strings_to_urls": False,
                                     "strings_to_numbers": False})
    header = book.add_format({"bold": True, "font_color": "#FFFFFF", "bg_color": f"#{_BRAND}", "border": 1})
    for part, start in enumerate(range(0, max(len(records), 1), _MAX_ROWS), start=1):
        ws = book.add_worksheet("Records" if part == 1 else f"Records ({part})")
        for col, (text, width) in enumerate(_RECORD_HEADERS):
            ws.set_column(col, col, width)
            ws.write_string(0, col, text, header)
        chunk = records[start:start + _MAX_ROWS]
        for n, rec in enumerate(chunk, start=1):
            for col, value in enumerate(_record_row(result, rec)):
                ws.write(n, col, clean_text(value))
        ws.freeze_panes(1, 0)
        ws.autofilter(0, 0, max(len(chunk), 1), len(_RECORD_HEADERS) - 1)
    book.close()
    return buf.getvalue()


def _record_row(check: dict[str, Any], rec: dict[str, Any]) -> tuple:
    return (check["id"], check["name"], check["field"], check["severity"].title(), rec["sheet"], rec["row_no"],
            rec["object_key"], rec["material_type"], rec["value"], rec["detail"])
