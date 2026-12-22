"""Excel export of the Data Profiling normalization / anomaly report."""

from __future__ import annotations

import io
from datetime import datetime
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.worksheet import Worksheet

from app.utils.precheck_report_excel import add_precheck_sheets, clean_text
from app.utils.rules_excel import (
    _BAND, _BOX, _BRAND, _MUTED, _apply_severity, _page_setup, _safe_sheet_name,
    _style_body_cell, _write_header, _write_title,
)

_COLUMNS: list[tuple[str, int, bool]] = [
    ("S.No", 7, True), ("Severity", 11, True), ("Category", 22, False), ("Column", 22, False),
    ("Issue", 48, False), ("Affected", 11, True), ("% of Rows", 10, True),
    ("Example Rows", 18, False), ("Example Values", 40, False), ("Suggested Fix", 50, False),
]


def _finding_values(i: int, f: dict[str, Any], include_sheet: bool) -> list[Any]:
    rows = ", ".join(str(e["row"]) for e in f["examples"] if e.get("row"))
    values = "\n".join(f"\"{clean_text(e['value'])}\"" + (f"  (row {e['row']})" if e.get("row") else "") for e in f["examples"])
    out = [i, f["severity"].title(), f["category"], f["column"], f["issue"], f["count"],
           f["pct"] / 100 if f.get("pct") else None, rows, values, f["fix"]]
    if include_sheet:
        out.insert(3, f["sheet"])
    return out


def _findings_sheet(
    ws: Worksheet, title: str, subtitle: str, findings: list[dict[str, Any]], include_sheet: bool = False,
) -> None:
    columns = list(_COLUMNS)
    if include_sheet:
        columns.insert(3, ("Sheet", 20, False))
    headers = [c[0] for c in columns]
    pct_col, values_col = headers.index("% of Rows") + 1, headers.index("Example Values") + 1
    _write_title(ws, title, subtitle, len(headers))
    header_row = 4
    _write_header(ws, header_row, headers, [c[1] for c in columns])
    for i, f in enumerate(findings, start=1):
        row = header_row + i
        for col, (value, (_, _, centered)) in enumerate(zip(_finding_values(i, f, include_sheet), columns), start=1):
            c = ws.cell(row=row, column=col, value=value)
            _style_body_cell(c, i % 2 == 0, centered)
        ws.cell(row=row, column=pct_col).number_format = "0.0%"
        ws.cell(row=row, column=values_col).font = Font(name="Consolas", size=9)
        _apply_severity(ws.cell(row=row, column=2), f["severity"])
    if not findings:
        ws.cell(row=header_row + 1, column=1, value="No findings — this sheet looks clean.").font = Font(italic=True, color=_MUTED)
    ws.auto_filter.ref = f"A{header_row}:{get_column_letter(len(headers))}{header_row + max(len(findings), 1)}"
    ws.freeze_panes = ws.cell(row=header_row + 1, column=5)
    _page_setup(ws, header_row)


def _summary(ws: Worksheet, profile: dict[str, Any], sheet_links: list[tuple[str, str, list[dict[str, Any]]]],
             run: dict[str, Any] | None = None) -> None:
    q = profile["quality"]
    s = q["summary"]
    _write_title(ws, "Data Normalization & Anomaly Report",
                 f"File: {profile['filename']}   |   Generated: {datetime.now():%Y-%m-%d %H:%M}   |   "
                 "Computed locally — no AI", 8)
    info = [
        ("File", profile["filename"]),
        ("Sheets / Rows / Columns", f"{profile['sheet_count']} / {profile['total_rows']:,} / {profile['total_columns']:,}"),
        ("Total findings", s["findings"]),
        ("High / Medium / Low", f"{s['by_severity']['high']} / {s['by_severity']['medium']} / {s['by_severity']['low']}"),
        ("Affected values", f"{s['affected_values']:,}"),
        ("Columns affected", s["columns_affected"]),
    ]
    if run:
        rs = run["summary"]
        info.append(("Pre-checks & SAP rules", f"{rs['failed']} failed / {rs['passed']} passed / {rs['not_run']} not run"))
    else:
        info.append(("Pre-checks & SAP rules", "Not run for this profile"))
    for off, (k, v) in enumerate(info):
        r = 4 + off
        kc = ws.cell(row=r, column=1, value=k)
        kc.font = Font(name="Calibri", size=10, bold=True, color=_MUTED)
        kc.fill = PatternFill("solid", fgColor=_BAND)
        kc.border = _BOX
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        vc = ws.cell(row=r, column=2, value=v)
        vc.alignment = Alignment(horizontal="left")
        for col in range(2, 5):
            ws.cell(row=r, column=col).border = _BOX

    # Findings per sheet (with links) and per category, side by side
    hr = 4 + len(info) + 2
    _write_header(ws, hr, ["Sheet", "Rows", "Findings", "High", "Medium", "Low"], [30, 12, 11, 10, 10, 10])
    for i, (label, ws_name, fs) in enumerate(sheet_links, start=1):
        rows = next((sh["rows"] for sh in profile["sheets"] if sh["name"] == label), "")
        vals = [label, rows, len(fs)] + [sum(1 for f in fs if f["severity"] == sev) for sev in ("high", "medium", "low")]
        for col, v in enumerate(vals, start=1):
            c = ws.cell(row=hr + i, column=col, value=v)
            _style_body_cell(c, i % 2 == 0, col > 1)
        link = ws.cell(row=hr + i, column=1)
        link.hyperlink = Hyperlink(ref=link.coordinate, location=f"'{ws_name}'!A1")
        link.font = Font(name="Calibri", size=10, color=_BRAND, underline="single")
        for col, sev in zip(range(4, 7), ("high", "medium", "low")):
            if ws.cell(row=hr + i, column=col).value:
                _apply_severity(ws.cell(row=hr + i, column=col), sev)

    ws.cell(row=hr, column=8, value="Category")
    ws.cell(row=hr, column=9, value="Findings")
    for col in (8, 9):
        c = ws.cell(row=hr, column=col)
        c.fill, c.font, c.border = PatternFill("solid", fgColor=_BRAND), Font(bold=True, color="FFFFFF", size=10), _BOX
    ws.column_dimensions["H"].width = 26
    ws.column_dimensions["I"].width = 11
    for i, (cat, n) in enumerate(s["by_category"].items(), start=1):
        for col, v in ((8, cat), (9, n)):
            _style_body_cell(ws.cell(row=hr + i, column=col, value=v), i % 2 == 0, col == 9)
    _page_setup(ws, hr)


def build_quality_workbook(
    profile: dict[str, Any], run: dict[str, Any] | None = None, failing: list[dict[str, Any]] | None = None,
    library: list[dict[str, Any]] | None = None,
) -> bytes:
    """Summary + pre-check sheets (when a run is given) + one worksheet of findings per source sheet (+ Cross-Sheet), plus an All Findings sheet."""
    findings = profile["quality"]["findings"]
    wb = Workbook()
    summary_ws = wb.active
    summary_ws.title = "Summary"
    used = {"summary", "all findings"}
    if run:
        add_precheck_sheets(wb, run, failing or [], profile["filename"], used, library)

    groups = [sh["name"] for sh in profile["sheets"]]
    if any(f["sheet"] == "(cross-sheet)" or f["category"] == "Referential mismatch" for f in findings):
        groups.append("(cross-sheet)")
    links: list[tuple[str, str, list[dict[str, Any]]]] = []
    for g in groups:
        if g == "(cross-sheet)":
            fs = [f for f in findings if f["sheet"] == g or f["category"] == "Referential mismatch"]
            title = "Cross-Sheet Consistency"
        else:
            fs = [f for f in findings if f["sheet"] == g and f["category"] != "Referential mismatch"]
            title = f"{g} — Normalization & Anomalies"
        ws_name = _safe_sheet_name("Cross-Sheet" if g == "(cross-sheet)" else g, used)
        _findings_sheet(wb.create_sheet(ws_name), title, f"File: {profile['filename']}   |   Findings: {len(fs)}", fs)
        links.append(("Cross-Sheet" if g == "(cross-sheet)" else g, ws_name, fs))

    all_ws = wb.create_sheet("All Findings")
    _findings_sheet(all_ws, "All Findings", f"File: {profile['filename']}   |   Findings: {len(findings)}",
                    findings, include_sheet=True)

    _summary(summary_ws, profile, links, run)
    wb.properties.title = f"Normalization report — {profile['filename']}"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
