"""The Excel report of Run checks on the records of a cross-system match.

    Summary          which records were checked (their outcome), with which rules, and how many checks failed; why
                     rules did not run (a field not mapped, a table the records do not fill)
    Checks           one row per check, failed first; an error count opens its first failing row
    Failing records  every failing value with the record it belongs to (file and line), at most 5,000 per check
    Duplicate groups records that share their id, a group's values (Name, Address ...) or a step's (Name + Address)
    Field summary    every field checked: filled, blank, only zeros, distinct values, and the checks on it
"""

from __future__ import annotations

import io
import time
from typing import Any

import xlsxwriter

from app.services import cross_match as cm
from app.services import match_checks

_STATUS = {"failed": ("Failed", "#FBE8EB", "#B00020"), "passed": ("Passed", "#E6F4EC", "#107E3E"),
           "not_run": ("Not run", "#EEF2F7", "#556B82"), "info": ("Count", "#E8F1FB", "#0854A0")}
_RULE_STATUS = {"active": "switched-on rules", "inactive": "switched-off rules only", "all": "all rules (on and off)"}
_MAX_TEXT = 32_000


def _t(v: Any) -> str:
    s = "" if v is None else str(v)
    return s[:_MAX_TEXT]


def what_was_checked(out: dict[str, Any], la: str, lb: str) -> str:
    opts = out["options"]
    picked = ", ".join(o["label"] for o in out["outcomes"] if o["id"] in opts["outcomes"]) or "–"
    what = []
    if opts["sap_rules"]:
        what.append(f"SAP rules ({_RULE_STATUS.get(opts['rule_status'], opts['rule_status'])}"
                    f"{', domain ' + opts['domain'] if opts['domain'] else ''}"
                    f"{', ' + str(len(opts['rule_sheets'])) + ' rule sheets' if opts.get('rule_sheets') is not None else ''})")
    if opts["material"]:
        what.append("material pre-checks")
    if opts.get("duplicates"):
        what.append("duplicate checks")
    tables = "; ".join(f"{t}: {', '.join(cols)}" for t, cols in out["tables"].items())
    n = out.get("own") or 0
    own = f"; {n:,} other {lb} column{'s' if n != 1 else ''} under {'their' if n != 1 else 'its'} own name{'s' if n != 1 else ''}" if n else ""
    return (f"{out['checked']:,} {lb} records ({picked}) checked with {' and '.join(what)}, each {lb} field under the "
            f"{la} field it is mapped to ({tables or 'no field mapped'}{own}).")


def not_run_lines(out: dict[str, Any], lb: str) -> list[str]:
    lines = [f"Rules on {t} need fields {lb} has no mapped value for: {', '.join(fs)}. Map them in the field map to run "
             "these rules." for t, fs in (out.get("missing_fields") or {}).items()]
    absent = out.get("absent_tables") or {}
    if absent:
        top = ", ".join(f"{t} ({n})" for t, n in list(absent.items())[:12]) + (" …" if len(absent) > 12 else ".")
        lines.append(f"{sum(absent.values()):,} rules are on tables these records do not fill: {top}")
    return lines


def build(cid: str) -> bytes:
    out = match_checks.stored(cid)
    if out is None:
        raise ValueError("Run the checks first.")
    meta = cm.get(cid)
    la, lb = meta["sides"]["a"]["label"], meta["sides"]["b"]["label"]
    results, records, fields = out["results"], out["records"], out["fields"]
    buffer = io.BytesIO()
    book = xlsxwriter.Workbook(buffer, {"constant_memory": True, "strings_to_numbers": False,
                                        "strings_to_urls": False, "strings_to_formulas": False})
    base = {"font_name": "Calibri", "font_size": 10, "valign": "top"}
    add = book.add_format
    title = add({**base, "bold": True, "font_size": 16, "font_color": "#063B75"})
    h2 = add({**base, "bold": True, "font_size": 12, "font_color": "#063B75", "bottom": 1, "bottom_color": "#0854A0"})
    muted = add({**base, "font_color": "#556B82", "italic": True})
    warn = add({**base, "bold": True, "font_color": "#B35600"})
    head = add({**base, "bold": True, "font_color": "#FFFFFF", "bg_color": "#0854A0", "border": 1, "border_color": "#FFFFFF",
                "text_wrap": True, "valign": "vcenter"})
    num = add({**base, "num_format": "#,##0"})
    pct = add({**base, "num_format": "0.0%"})
    wrap = add({**base, "text_wrap": True})
    link = add({**base, "font_color": "#0854A0", "underline": 1, "bold": True})
    status = {k: add({**base, "bold": True, "bg_color": bg, "font_color": fg}) for k, (_, bg, fg) in _STATUS.items()}
    none = add({**base, "bold": True, "font_color": "#B00020", "num_format": "#,##0"})
    failing = records[records["bucket"] == ""] if len(records) else records     # count buckets are not failures
    first: dict[str, int] = {}
    for n, key in enumerate(failing["check_key"].tolist(), start=4):
        first.setdefault(key, n)

    # ── Summary ──
    ws = book.add_worksheet("Summary")
    ws.hide_gridlines(2)
    ws.set_column(0, 0, 30)
    ws.set_column(1, 1, 12)
    ws.set_column(2, 2, 90)
    ws.write(0, 0, f"{meta['name']}: checks on {lb} records", title)
    ws.write(1, 0, f"Run {time.strftime('%d %b %Y %H:%M', time.localtime(out['at']))} · as Run checks in Data profiling", muted)
    row = 2
    if out.get("stale"):
        ws.write(row, 0, "The match ran again since these checks: run the checks again to check the current records.", warn)
        row += 1
    row += 1
    ws.write(row, 0, "What was checked", h2)
    row += 1
    ws.write(row, 0, what_was_checked(out, la, lb), muted)
    row += 2
    for c, h in enumerate(["Records", "Count", "Checked"]):
        ws.write(row, c, h, head)
    row += 1
    for o in out["outcomes"]:
        ws.write(row, 0, o["label"])
        ws.write_number(row, 1, o["count"], num)
        ws.write(row, 2, "yes" if o["id"] in out["options"]["outcomes"] else "")
        row += 1
    row += 1
    ws.write(row, 0, "Result", h2)
    row += 1
    sm = out["summary"]
    for c, h in enumerate(["Checks", "Count", "What to do"]):
        ws.write(row, c, h, head)
    row += 1
    for k, todo in [("failed", "correct these records before loading them → sheets \"Checks\" and \"Failing records\""),
                    ("passed", ""), ("info", "counts of values (material pre-checks)"),
                    ("not_run", "the rule's table or field is not among the records' fields; see below")]:
        ws.write(row, 0, _STATUS[k][0], status[k])
        ws.write_number(row, 1, sm.get(k, 0), num)
        ws.write(row, 2, todo, wrap)
        row += 1
    ws.write(row, 0, f"{sm['errors']:,} failing values in all.", muted)
    row += 1
    for line in out["notes"] + not_run_lines(out, lb):
        ws.write(row, 0, line, muted)
        row += 1

    # ── Checks ──
    ws = book.add_worksheet("Checks")
    heads = [("Status", 9), ("Check ID", 13), ("Source", 11), ("Domain / Area", 18), ("Table", 10), ("Field", 16),
             ("Check", 44), ("Severity", 9), ("Records", 9), ("Unique", 9), ("Errors", 9), ("Error %", 8),
             ("Note", 44), ("Condition", 44)]
    ws.write(0, 0, f"Checks on the {lb} records, failed first", h2)
    ws.write(1, 0, f"Failed {sm['failed']} · passed {sm['passed']} · not run {sm['not_run']}. Click an error count to see "
                   "its rows.", muted)
    for c, (h, w) in enumerate(heads):
        ws.write(3, c, h, head)
        ws.set_column(c, c, w)
    ws.freeze_panes(4, 0)
    for r, x in enumerate(results, start=4):
        ran = x["status"] != "not_run"
        ws.write(r, 0, _STATUS.get(x["status"], (x["status"],))[0], status.get(x["status"]))
        ws.write_string(r, 1, _t(x["id"]))
        ws.write(r, 2, {"rule": "SAP rule", "duplicate": "Duplicate"}.get(x["source"], "Pre-check"))
        ws.write_string(r, 3, _t(x["group"]))
        ws.write_string(r, 4, _t(x["sheet"]))
        ws.write_string(r, 5, _t(x["field"]))
        ws.write_string(r, 6, _t(x["name"]))
        ws.write(r, 7, _t(x["severity"]).title())
        if ran:
            ws.write_number(r, 8, x["total"], num)
            ws.write_number(r, 9, x["unique"], num)
            if x["kind"] == "check" and x["key"] in first and x["error_count"]:
                ws.write_url(r, 10, f"internal:'Failing records'!A{first[x['key']] + 1}", link, str(x["error_count"]))
            elif x["kind"] == "check":
                ws.write_number(r, 10, x["error_count"], num)
            if x["kind"] == "check" and x["total"]:
                ws.write_number(r, 11, x["error_count"] / x["total"], pct)
        note = x["reason"] or (x["fix"] or x["detail"] if x["status"] == "failed" else "")
        if x["error_count"] > match_checks.MAX_ROWS_PER_CHECK:
            note = (note + " " if note else "") + f"First {match_checks.MAX_ROWS_PER_CHECK:,} rows listed."
        ws.write_string(r, 12, _t(note))
        ws.write_string(r, 13, _t(x.get("condition")))
    if results:
        ws.autofilter(3, 0, 3 + len(results), len(heads) - 1)

    # ── Failing records ──
    ws = book.add_worksheet("Failing records")
    heads = [("Check ID", 13), ("Check", 40), ("Field", 16), ("Severity", 9), (f"{lb} record", 22), ("File · line", 24),
             (f"{la} table", 10), ("Value", 34), ("Detail", 50)]
    ws.write(0, 0, f"{lb} records that fail a check", h2)
    ws.write(1, 0, f"Every failing value, at most {match_checks.MAX_ROWS_PER_CHECK:,} per check, in the order of the sheet "
                   "\"Checks\".", muted)
    for c, (h, w) in enumerate(heads):
        ws.write(3, c, h, head)
        ws.set_column(c, c, w)
    ws.freeze_panes(4, 0)
    by_key = {x["key"]: x for x in results}
    n = 0
    for n, rec in enumerate(failing.itertuples(index=False), start=1):
        x, r = by_key.get(rec.check_key, {}), 3 + n
        ws.write_string(r, 0, _t(x.get("id")))
        ws.write_string(r, 1, _t(x.get("name")))
        ws.write_string(r, 2, _t(x.get("field")))
        ws.write(r, 3, _t(x.get("severity")).title())
        ws.write_string(r, 4, _t(rec.record))
        ws.write_string(r, 5, f"{rec.source} · line {rec.line}")
        ws.write_string(r, 6, _t(rec.table))
        ws.write_string(r, 7, _t(rec.value))
        ws.write_string(r, 8, _t(rec.detail or x.get("detail")))
    if n:
        ws.autofilter(3, 0, 3 + n, len(heads) - 1)
    else:
        ws.write(4, 0, "No check failed: no record to correct." if results else "No check was run.", muted)

    # ── Duplicate groups ──
    ws = book.add_worksheet("Duplicate groups")
    heads = [("Check ID", 10), ("Duplicate", 22), ("Shared value", 50), ("Records", 9), (f"{lb} records", 50),
             ("File · line", 60)]
    ws.write(0, 0, f"{lb} records that are duplicates of each other", h2)
    ws.write(1, 0, "Compared as in the match: case, punctuation and accents do not matter, LIMITED = LTD. Largest groups "
                   f"first; at most {match_checks.MAX_DUP_GROUPS:,} groups per check.", muted)
    for c, (h, w) in enumerate(heads):
        ws.write(3, c, h, head)
        ws.set_column(c, c, w)
    ws.freeze_panes(4, 0)
    groups = out.get("dup_groups") or []
    for r, g in enumerate(groups, start=4):
        ws.write_string(r, 0, _t(by_key.get(g["check_key"], {}).get("id")))
        ws.write_string(r, 1, _t(g["check"]))
        ws.write_string(r, 2, _t(g["value"]))
        ws.write_number(r, 3, g["count"], num)
        more = f" … (+{g['count'] - len(g['records'])})" if g["count"] > len(g["records"]) else ""
        ws.write_string(r, 4, _t(", ".join(g["records"]) + more))
        ws.write_string(r, 5, _t("; ".join(g["where"]) + more))
    if groups:
        ws.autofilter(3, 0, 3 + len(groups), len(heads) - 1)
    elif out["options"].get("duplicates"):
        ws.write(4, 0, "No duplicates among the checked records.", muted)
    else:
        ws.write(4, 0, "Duplicates were not part of this run.", muted)

    # ── Field summary ──
    ws = book.add_worksheet("Field summary")
    heads = [(f"{la} table", 10), ("Field", 18), (f"{lb} field", 20), ("Rows", 9), ("Filled", 9), ("Null / blank", 10),
             ("Only zeros", 9), ("Fill %", 8), ("Distinct", 9), ("Checks", 8), ("Failed", 8), ("Errors", 9)]
    ws.write(0, 0, "Fields of the checked records", h2)
    ws.write(1, 0, "Filled values leave out nulls, blanks and values that are only zeros.", muted)
    for c, (h, w) in enumerate(heads):
        ws.write(3, c, h, head)
        ws.set_column(c, c, w)
    ws.freeze_panes(4, 0)
    for r, f in enumerate(fields, start=4):
        ws.write_string(r, 0, _t(f["sheet"]))
        ws.write_string(r, 1, _t(f["field"]))
        ws.write_string(r, 2, _t(f.get("from")))
        ws.write_number(r, 3, f["rows"], num)
        ws.write_number(r, 4, f["filled"], num if f["filled"] else none)
        ws.write_number(r, 5, f["blank"], num)
        ws.write_number(r, 6, f["zero"], num)
        if f["rows"]:
            ws.write_number(r, 7, f["filled"] / f["rows"], pct)
        ws.write_number(r, 8, f["distinct"], num)
        ws.write_number(r, 9, f.get("checks", 0), num)
        ws.write_number(r, 10, f.get("failed", 0), num)
        ws.write_number(r, 11, f.get("errors", 0), num)
    if fields:
        ws.autofilter(3, 0, 3 + len(fields), len(heads) - 1)
    book.close()
    return buffer.getvalue()
