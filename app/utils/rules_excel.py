"""Professional Excel export for SAP data validation rules (one sheet per domain)."""

from __future__ import annotations

import io
import re
from datetime import datetime
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.worksheet import Worksheet

# ── Palette (SAP Fiori-inspired) ───────────────────────────────────────────
_BRAND = "0854A0"
_BRAND_DARK = "063B75"
_BAND = "F5F8FC"
_BORDER = "D1D5DB"
_MUTED = "556B82"

_SEVERITY_STYLE = {
    "critical": ("FBE8EB", "B00020"),
    "high":     ("FDF1E5", "DF6E0C"),
    "medium":   ("E8F1FB", "0854A0"),
    "low":      ("E6F4EC", "107E3E"),
}
_SEVERITY_ORDER = {"critical": 0, "high": 1, "medium": 2, "low": 3}
_SOURCE_LABEL = {"llm_generated": "AI Generated", "file_analyzed": "File Analysis", "manual": "Manual"}

_THIN = Side(style="thin", color=_BORDER)
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HEADER_FILL = PatternFill("solid", fgColor=_BRAND)
_HEADER_FONT = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
_TITLE_FONT = Font(name="Calibri", size=16, bold=True, color=_BRAND_DARK)
_SUBTITLE_FONT = Font(name="Calibri", size=10, italic=True, color=_MUTED)
_BODY_FONT = Font(name="Calibri", size=10)
_WRAP_TOP = Alignment(wrap_text=True, vertical="top")
_CENTER = Alignment(horizontal="center", vertical="top", wrap_text=True)

# (header, rule key / callable, width, centered)
_RULE_COLUMNS: list[tuple[str, Any, int, bool]] = [
    ("S.No",            None,               7,  True),
    ("Error Number",    "error_number",     14, True),
    ("Rule Name",       "rule_name",        36, False),
    ("Sub-topic",       "sub_topic",        22, False),
    ("SAP Table",       "table_name",       13, True),
    ("SAP Field",       "field_name",       18, True),
    ("Rule Type",       lambda r: (r.get("rule_type") or "custom").title(), 14, True),
    ("Condition",       "condition",        34, False),
    ("Expected Value",  "expected_value",   30, False),
    ("Error Message",   "error_message",    40, False),
    ("Severity",        lambda r: (r.get("severity") or "medium").title(), 11, True),
    ("Status",          lambda r: "Active" if r.get("is_active", True) else "Inactive", 10, True),
    ("Description",     "description",      55, False),
    ("Validation Code", "validation_code",  45, False),
    ("Source",          lambda r: _SOURCE_LABEL.get(r.get("source", ""), r.get("source", "")), 14, True),
    ("Rule ID",         "rule_id",          14, True),
    ("Created",         lambda r: _fmt_date(r.get("created_at")), 17, True),
    ("Updated",         lambda r: _fmt_date(r.get("updated_at")), 17, True),
]


def _fmt_date(value: Any) -> str:
    if not value:
        return ""
    try:
        return datetime.fromisoformat(str(value).rstrip("Z")).strftime("%Y-%m-%d %H:%M")
    except ValueError:
        return str(value)


def _safe_sheet_name(name: str, used: set[str]) -> str:
    base = re.sub(r"[\[\]:*?/\\]", "-", name).strip("'")[:31] or "Sheet"
    candidate, n = base, 2
    while candidate.lower() in used:
        suffix = f" ({n})"
        candidate = base[: 31 - len(suffix)] + suffix
        n += 1
    used.add(candidate.lower())
    return candidate


def _write_title(ws: Worksheet, title: str, subtitle: str, span: int) -> None:
    last = get_column_letter(span)
    ws.merge_cells(f"A1:{last}1")
    ws.merge_cells(f"A2:{last}2")
    ws["A1"] = title
    ws["A1"].font = _TITLE_FONT
    ws["A1"].alignment = Alignment(vertical="center")
    ws["A2"] = subtitle
    ws["A2"].font = _SUBTITLE_FONT
    ws.row_dimensions[1].height = 28
    for col in range(1, span + 1):
        ws.cell(row=3, column=col).border = Border(top=Side(style="medium", color=_BRAND))


def _write_header(ws: Worksheet, row: int, headers: list[str], widths: list[int]) -> None:
    for idx, (text, width) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(row=row, column=idx, value=text)
        c.fill = _HEADER_FILL
        c.font = _HEADER_FONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _BOX
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.row_dimensions[row].height = 30


def _style_body_cell(cell, banded: bool, centered: bool) -> None:
    cell.font = _BODY_FONT
    cell.border = _BOX
    cell.alignment = _CENTER if centered else _WRAP_TOP
    if banded:
        cell.fill = PatternFill("solid", fgColor=_BAND)


def _apply_severity(cell, severity: str) -> None:
    fill, font = _SEVERITY_STYLE.get(severity.lower(), _SEVERITY_STYLE["medium"])
    cell.fill = PatternFill("solid", fgColor=fill)
    cell.font = Font(name="Calibri", size=10, bold=True, color=font)


def _page_setup(ws: Worksheet, header_row: int) -> None:
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = f"{header_row}:{header_row}"
    ws.oddFooter.center.text = "Page &P of &N"
    ws.oddFooter.right.text = "&A"
    ws.sheet_view.showGridLines = False


# (domain label, source sheet name or "", worksheet name, rules)
_Group = tuple[str, str, str, list[dict[str, Any]]]


def _rules_sheet(
    ws: Worksheet, domain_label: str, source_sheet: str, color: str,
    project_name: str, rules: list[dict[str, Any]],
) -> None:
    headers = [c[0] for c in _RULE_COLUMNS]
    widths = [c[2] for c in _RULE_COLUMNS]
    active = sum(1 for r in rules if r.get("is_active", True))
    title = f"{source_sheet} — Validation Rules" if source_sheet else f"{domain_label} — Validation Rules"
    subtitle = f"Project: {project_name}   |   Domain: {domain_label}   |   "
    if source_sheet:
        subtitle += f"Source sheet: {source_sheet}   |   "
    subtitle += (f"Rules: {len(rules)}   |   Active: {active}   |   "
                 f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    _write_title(ws, title, subtitle, len(headers))
    if color:
        ws.sheet_properties.tabColor = color.lstrip("#")

    header_row = 4
    _write_header(ws, header_row, headers, widths)

    sev_col = headers.index("Severity") + 1
    status_col = headers.index("Status") + 1
    err_col = headers.index("Error Number") + 1
    code_col = headers.index("Validation Code") + 1

    ordered = sorted(
        rules,
        key=lambda r: (
            (r.get("table_name") or "").upper(),
            (r.get("field_name") or "").upper(),
            _SEVERITY_ORDER.get((r.get("severity") or "medium").lower(), 9),
            r.get("error_number") or "",
        ),
    )
    for i, rule in enumerate(ordered, start=1):
        row = header_row + i
        banded = i % 2 == 0
        for col_idx, (_, key, _, centered) in enumerate(_RULE_COLUMNS, start=1):
            if key is None:
                value: Any = i
            elif callable(key):
                value = key(rule)
            else:
                value = rule.get(key) or ""
            c = ws.cell(row=row, column=col_idx, value=value)
            _style_body_cell(c, banded, centered)
        _apply_severity(ws.cell(row=row, column=sev_col), rule.get("severity") or "medium")
        status = ws.cell(row=row, column=status_col)
        status.font = Font(name="Calibri", size=10, bold=True,
                           color="107E3E" if rule.get("is_active", True) else "9CA3AF")
        ws.cell(row=row, column=err_col).font = Font(name="Calibri", size=10, bold=True, color="B00020")
        ws.cell(row=row, column=code_col).font = Font(name="Consolas", size=9, color="1E293B")

    last_row = header_row + max(len(ordered), 1)
    ws.auto_filter.ref = f"A{header_row}:{get_column_letter(len(headers))}{last_row}"
    ws.freeze_panes = ws.cell(row=header_row + 1, column=4)  # keep S.No / Error # / Rule Name visible
    _page_setup(ws, header_row)


def _summary_sheet(
    ws: Worksheet,
    project: dict[str, Any],
    scope_label: str,
    groups: list[_Group],
) -> None:
    headers = ["Domain", "Source Sheet", "Worksheet", "Total Rules", "Active", "Inactive",
               "Critical", "High", "Medium", "Low", "SAP Tables", "SAP Fields"]
    widths = [28, 24, 26, 12, 10, 10, 10, 10, 10, 10, 36, 12]
    _write_title(
        ws,
        "SAP Data Validation Rules",
        f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}   |   Scope: {scope_label}",
        len(headers),
    )

    all_rules = [r for *_, rs in groups for r in rs]
    info = [
        ("Project", project.get("name", "")),
        ("Description", project.get("description", "") or "—"),
        ("Domains", len({g[0] for g in groups})),
        ("Source Sheets", len({(g[0], g[1]) for g in groups if g[1]})),
        ("Total Rules", len(all_rules)),
        ("Active Rules", sum(1 for r in all_rules if r.get("is_active", True))),
    ]
    for offset, (k, v) in enumerate(info):
        row = 4 + offset
        kc = ws.cell(row=row, column=1, value=k)
        kc.font = Font(name="Calibri", size=10, bold=True, color=_MUTED)
        kc.border = _BOX
        kc.fill = PatternFill("solid", fgColor=_BAND)
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=5)
        vc = ws.cell(row=row, column=2, value=v)
        vc.font = Font(name="Calibri", size=10, bold=k in ("Project", "Total Rules"))
        vc.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        for col in range(2, 6):
            ws.cell(row=row, column=col).border = _BOX

    header_row = 4 + len(info) + 2
    _write_header(ws, header_row, headers, widths)

    totals = [0] * 7
    for i, (label, source_sheet, ws_name, rules) in enumerate(groups, start=1):
        row = header_row + i
        sev = {s: sum(1 for r in rules if (r.get("severity") or "medium").lower() == s) for s in _SEVERITY_ORDER}
        active = sum(1 for r in rules if r.get("is_active", True))
        tables = sorted({(r.get("table_name") or "").strip() for r in rules if r.get("table_name")})
        fields = {(r.get("table_name"), r.get("field_name")) for r in rules if r.get("field_name")}
        values = [label, source_sheet or "—", ws_name, len(rules), active, len(rules) - active,
                  sev["critical"], sev["high"], sev["medium"], sev["low"], ", ".join(tables), len(fields)]
        for j, v in enumerate([len(rules), active, len(rules) - active, *sev.values()]):
            totals[j] += v
        for col, v in enumerate(values, start=1):
            c = ws.cell(row=row, column=col, value=v)
            _style_body_cell(c, i % 2 == 0, col not in (1, 2, 11))
        link = ws.cell(row=row, column=3)
        link.hyperlink = Hyperlink(ref=link.coordinate, location=f"'{ws_name}'!A1")
        link.font = Font(name="Calibri", size=10, color=_BRAND, underline="single")
        for col, s in zip(range(7, 11), _SEVERITY_ORDER):
            if ws.cell(row=row, column=col).value:
                _apply_severity(ws.cell(row=row, column=col), s)

    total_row = header_row + len(groups) + 1
    total_values = ["TOTAL", "", "", *totals, "", ""]
    for col, v in enumerate(total_values, start=1):
        c = ws.cell(row=total_row, column=col, value=v)
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=_BRAND_DARK)
        c.border = _BOX
        c.alignment = Alignment(horizontal="center" if col > 1 else "left", vertical="center")

    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)
    _page_setup(ws, header_row)


def _field_coverage_sheet(ws: Worksheet, groups: list[_Group]) -> None:
    headers = ["Domain", "Source Sheet", "SAP Table", "SAP Field", "Rule Count", "Highest Severity",
               "Rule Types", "Error Numbers", "Rule Names"]
    widths = [26, 22, 14, 20, 11, 15, 30, 30, 60]
    _write_title(ws, "Field Coverage — Rules per Column",
                 "Every validated column per source sheet with the rules applied to it", len(headers))
    header_row = 4
    _write_header(ws, header_row, headers, widths)

    row = header_row
    for label, source_sheet, _, rules in groups:
        by_field: dict[tuple[str, str], list[dict[str, Any]]] = {}
        for r in rules:
            key = ((r.get("table_name") or "—").strip(), (r.get("field_name") or "—").strip())
            by_field.setdefault(key, []).append(r)
        for (table, field), grp in sorted(by_field.items(), key=lambda kv: (kv[0][0].upper(), kv[0][1].upper())):
            row += 1
            top = min(grp, key=lambda r: _SEVERITY_ORDER.get((r.get("severity") or "medium").lower(), 9))
            top_sev = (top.get("severity") or "medium").lower()
            values = [
                label, source_sheet or "—", table, field, len(grp), top_sev.title(),
                ", ".join(sorted({(r.get("rule_type") or "custom").title() for r in grp})),
                ", ".join(r.get("error_number") for r in grp if r.get("error_number")),
                "\n".join(f"• {r.get('rule_name', '')}" for r in grp),
            ]
            banded = (row - header_row) % 2 == 0
            for col, v in enumerate(values, start=1):
                c = ws.cell(row=row, column=col, value=v)
                _style_body_cell(c, banded, col in (3, 4, 5, 6))
            _apply_severity(ws.cell(row=row, column=6), top_sev)

    ws.auto_filter.ref = f"A{header_row}:{get_column_letter(len(headers))}{max(row, header_row + 1)}"
    ws.freeze_panes = ws.cell(row=header_row + 1, column=5)
    _page_setup(ws, header_row)


def build_rules_workbook(
    project: dict[str, Any],
    rules: list[dict[str, Any]],
    domain_registry: dict[str, dict[str, Any]],
    scope_label: str = "All domains",
) -> bytes:
    """Build the workbook: Summary, one worksheet per source sheet (per domain), and Field Coverage."""
    wb = Workbook()
    summary_ws = wb.active
    summary_ws.title = "Summary"
    used = {"summary", "field coverage"}

    by_domain: dict[str, list[dict[str, Any]]] = {}
    for r in rules:
        by_domain.setdefault(r.get("domain") or "unassigned", []).append(r)

    # Registry order first, then any unknown domains alphabetically
    domain_order = [d for d in domain_registry if d in by_domain] + sorted(
        d for d in by_domain if d not in domain_registry
    )

    groups: list[_Group] = []
    for domain_id in domain_order:
        info = domain_registry.get(domain_id, {})
        label = info.get("label") or domain_id.replace("_", " ").title()

        by_sheet: dict[str, list[dict[str, Any]]] = {}
        for r in by_domain[domain_id]:
            by_sheet.setdefault((r.get("sheet_name") or "").strip(), []).append(r)
        # Source sheets in the order their rules were first created (≈ workbook order); unsheeted last
        ordered = sorted(
            by_sheet.items(),
            key=lambda kv: (kv[0] == "", min(str(r.get("created_at") or "") for r in kv[1]), kv[0].lower()),
        )
        for source_sheet, sheet_rules in ordered:
            if source_sheet:
                tab = source_sheet
            elif len(by_sheet) > 1:
                tab = f"{label} (general)"
            else:
                tab = label
            ws_name = _safe_sheet_name(tab, used)
            _rules_sheet(wb.create_sheet(ws_name), label, source_sheet, info.get("color", ""),
                         project.get("name", ""), sheet_rules)
            groups.append((label, source_sheet, ws_name, sheet_rules))

    _summary_sheet(summary_ws, project, scope_label, groups)
    if groups:
        _field_coverage_sheet(wb.create_sheet("Field Coverage"), groups)

    wb.properties.title = f"SAP Data Validation Rules — {project.get('name', '')}"
    wb.properties.creator = "SAP Rules Validator"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
