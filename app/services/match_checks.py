"""Run checks on the records of a cross-system match, as Data profiling's Run checks does on a profiled file.

The records picked by their outcome (by default the ones to load as new) are written under the field names of system
A, the system they go into: a field of B mapped to NAME1 of A's main table KNA1 becomes column NAME1 of a table KNA1,
one mapped to ADRC.STREET (a joined table) column STREET of a table ADRC. Columns of B that are not mapped keep their
own name. The project's saved SAP rules and the material pre-checks then find their tables and fields exactly as on a
profiled file, with the project's config tables for look-ups. The last run of a comparison is kept in its folder.
"""

from __future__ import annotations

import json
import logging
import pickle
import time
from typing import Any

import numpy as np
import pandas as pd

from app.services import cross_match as cm
from app.services import progress
from app.services.material_prechecks import SECTIONS, find_base_sheet, run_material_prechecks
from app.services.precheck_core import (
    EXCEL_ROW_OFFSET, ResultBuilder, SourceWorkbook, count_column, field_ref, field_summary, rule_ref, summarize,
)
from app.services.rule_runner import run_rules

logger = logging.getLogger(__name__)

DEFAULT_OUTCOMES = ("new",)           # records to load as new: created in A
MAX_ROWS_PER_CHECK = 5_000            # failing rows kept per check, as in the Data profiling report
RULE_STATUSES = ("active", "inactive", "all")
_RULES_PER_STEP = 12
_ORDER = {"failed": 0, "info": 1, "passed": 2, "not_run": 3}
_SEVERITY = {"critical": 0, "high": 1, "medium": 2, "low": 3}
_RECORD_COLUMNS = ["check_key", "bucket", "table", "record", "source", "line", "value", "detail"]
MAX_DUP_GROUPS = 2_000                # duplicate groups kept per check
_DUP_IDS_SHOWN = 50                   # record ids kept per duplicate group


def _rules(project_id: str, domain: str, rule_sheets: list[str] | None, rule_status: str,
           notes: list[str]) -> tuple[str, list[dict[str, Any]]]:
    """The saved SAP rules picked as in Run checks (the default project when the comparison has none)."""
    from app.services.precheck_service import pick_rules
    from app.services.rules_service import rules_service
    project_id = project_id or rules_service.get_default_project_id()
    return project_id, pick_rules(project_id, domain, rule_sheets, rule_status, notes)


def _references(project_id: str) -> dict[str, pd.DataFrame]:
    from app.services import config_tables
    return config_tables.load(project_id)


def new_record_tables(meta: dict[str, Any], b: pd.DataFrame, rows: np.ndarray,
                      ids: list[str]) -> tuple[dict[str, pd.DataFrame], list[dict[str, str]]]:
    """B rows as tables of A: {table: frame with the B record id first, then A's field names}, and which B column
    fills which A field. Fields of A's main table go to a table named after it, joined fields to their own table."""
    sa = meta["sides"]["a"]
    tables = cm._tables(sa)
    main_ids = [t for t in sa["main"] if t in tables] or list(tables)[:1]
    main = tables[main_ids[0]]["prefix"] if main_ids else "Records"
    joined = {tables[j["table"]]["prefix"] for j in sa["joins"] if j.get("table") in tables}
    part = b.iloc[rows]
    columns: dict[str, dict[str, np.ndarray]] = {}
    used: list[dict[str, str]] = []
    for m in meta.get("mapping") or []:
        fa, fb = m.get("a") or "", m.get("b") or ""
        if not fa or not fb or fb not in part.columns:
            continue
        head, _, rest = fa.partition(".")
        table, field = (head, rest) if rest and head in joined else (main, fa)
        cols = columns.setdefault(table, {})
        if field in cols:                       # two fields of B mapped to one field of A: the first one fills it
            continue
        cols[field] = part[fb].to_numpy()
        used.append({"table": table, "field": field, "from": fb})
    # columns of B not in the field map keep their own name: a B that is itself an SAP extract (KUNNR, ADRC.STREET)
    # is checked on every field it has
    mapped = {u["from"] for u in used}
    for c in cm.data_columns(part):
        if c in mapped:
            continue
        head, _, rest = c.partition(".")
        table, field = (head, rest) if rest else (main, c)
        cols = columns.setdefault(table, {})
        if field not in cols:
            cols[field] = part[c].to_numpy()
            used.append({"table": table, "field": field, "from": c, "own": "1"})
    id_head = f"{meta['sides']['b']['label']} record"
    frames = {t: pd.DataFrame({id_head: ids, **{f: v for f, v in cols.items() if f != id_head}})
              for t, cols in columns.items()}
    return frames, used


def duplicate_checks(meta: dict[str, Any], b: pd.DataFrame, rows: np.ndarray, ids: list[str],
                     used: list[dict[str, str]]) -> tuple[list[dict[str, Any]], list[tuple], list[dict[str, Any]]]:
    """Records among the checked ones that share their record id, or the values of a group (Name, Address ...) or of a
    step of several groups (Name + Address), compared as the match compares them: case, punctuation and accents do
    not matter, LIMITED == LTD. A group is keyed on its strongest "same record" level (e.g. ADDRESS1 + CITY +
    ZIP_CODE) and its country; a record with one of these fields empty is not compared.
    Returns check results, failing rows (as stored) and the duplicate groups."""
    lb = meta["sides"]["b"]["label"]
    a_name = {u["from"]: u["field"] for u in used}
    mapping = [m for m in meta.get("mapping") or [] if m.get("a") and m.get("b") and m["b"] in b.columns]
    groups = [g["name"] for g in cm.groups_of(meta)]
    members = {g: [m for m in mapping if cm.pair_group(m) == g] for g in groups}
    levels = cm.rules_of(meta)

    def key_fields(g: str) -> list[dict[str, Any]]:
        ms = members[g]
        same = next((r for r in levels if r["group"] == g and r["effect"] == "same"), None)
        picked = [m for m in ms if m["b"] in same["fields"]] if same else list(ms)
        country = [m for m in ms if "country" in (cm._kind(m["b"]), cm._kind(m["a"])) and m not in picked]
        return picked + country

    checks: list[tuple[str, list[dict[str, Any]], str]] = []
    id_cols = [c for c in meta["sides"]["b"].get("id_cols") or [] if c in b.columns]
    if id_cols:
        checks.append((f"{lb} record id", [{"b": c, "method": "exact"} for c in id_cols], "high"))
    for g in groups:
        if members[g]:
            checks.append((g, key_fields(g), "medium"))
    for st in cm.flow_of(meta):
        if len(st["groups"]) > 1:
            fields = [m for g in st["groups"] for m in key_fields(g)]
            checks.append((" + ".join(st["groups"]), fields, "high"))

    part = b.iloc[rows]
    sources, lines = part["_source"].to_numpy(), part["_line"].to_numpy()
    results, records, dup_groups = [], [], []
    for n, (label, fields, severity) in enumerate(checks, start=1):
        key = f"dup:{n}"
        names = " + ".join(a_name.get(m["b"], m["b"]) for m in fields)
        result = {"key": key, "id": f"DUP-{n:02d}", "name": f"Duplicate {label} among the checked records", "field": names,
                  "sheet": "", "severity": severity, "source": "duplicate", "group": "Duplicates", "kind": "check",
                  "status": "passed", "reason": "", "fix": "Keep one record of each group, or merge them, before loading.",
                  "detail": "", "total": len(rows), "unique": 0, "error_count": 0, "by_type": [], "rule_ref": "",
                  "condition": f"same {' + '.join(m['b'] for m in fields)} (compared as in the match)"}
        results.append(result)
        if not fields:
            result.update(status="not_run", reason="No field of this group is mapped.")
            continue
        norm = [cm.normalize(part[m["b"]], m.get("method") or "text").to_numpy() for m in fields]
        raw = [cm._as_text(part[m["b"]]) for m in fields]
        keys = pd.Series(["\x1f".join(v[r] for v in norm) if all(v[r] for v in norm) else None for r in range(len(rows))],
                         dtype=object)
        filled = keys.notna()
        if not filled.any():
            result.update(status="not_run", reason=f"{' + '.join(m['b'] for m in fields)} is empty in every checked record.")
            continue
        counts = keys[filled].value_counts()
        dup = filled & keys.map(counts).fillna(0).gt(1)
        result.update(unique=int(len(counts)), error_count=int(dup.sum()), status="failed" if dup.any() else "passed")
        if not dup.any():
            continue
        by_key: dict[str, list[int]] = {}
        for r in np.flatnonzero(dup.to_numpy()):
            by_key.setdefault(keys[r], []).append(int(r))
        ordered = sorted(by_key.values(), key=lambda rs: (-len(rs), rs[0]))
        listed = 0
        for k, rs in enumerate(ordered, start=1):
            value = " | ".join(raw[i][rs[0]] for i in range(len(fields)))
            if k <= MAX_DUP_GROUPS:
                dup_groups.append({"check_key": key, "check": label, "value": value, "count": len(rs),
                                   "records": [ids[r] for r in rs[:_DUP_IDS_SHOWN]],
                                   "where": [f"{sources[r]} · line {lines[r]}" for r in rs[:_DUP_IDS_SHOWN]]})
            for r in rs:
                if listed >= MAX_ROWS_PER_CHECK:
                    break
                listed += 1
                others = [ids[o] for o in rs if o != r]
                detail = f"same {label} as {', '.join(others[:5])}{' …' if len(others) > 5 else ''} (group {k}, {len(rs)} records)"
                records.append((key, "", "", ids[r], str(sources[r]), int(lines[r]),
                                " | ".join(raw[i][r] for i in range(len(fields))), detail))
    return results, records, dup_groups


def _path(cid: str):
    return cm._dir(cid) / "checks.pkl"


def run_checks(cid: str, material: bool = True, sap_rules: bool = True, domain: str = "", rule_status: str = "active",
               rule_sheets: list[str] | None = None, outcomes: list[str] | tuple[str, ...] = DEFAULT_OUTCOMES,
               project_id: str = "", duplicates: bool = True) -> dict[str, Any]:
    """Run the checks on the records of the picked outcomes and keep the outcome; returns it without the rows.
    The rules are those of `project_id` (the project open on the page), else of the comparison's project."""
    if not material and not sap_rules and not duplicates:
        raise ValueError("Select material pre-checks, SAP rules or duplicates.")
    meta = cm.get(cid)
    res = cm.result(cid)
    if res is None:
        raise ValueError("Run the match first.")
    b = cm.dataset(cid, meta, "b")
    if len(b) != len(res):
        raise ValueError("The files changed since the last run: run the match again.")
    names = cm.labels(meta)
    outcomes = [o for o in dict.fromkeys(outcomes or ()) if o in names]
    if not outcomes:
        raise ValueError("Pick the records to check (e.g. New).")
    rule_status = rule_status if rule_status in RULE_STATUSES else "active"
    progress.report(0, "Preparing the records", 0.05)
    b_ids = np.array(cm._id_text(b, meta["sides"]["b"]["id_cols"], res["b_row"].to_numpy()), dtype=object)
    finals = res["final"].to_numpy()
    sel = np.flatnonzero(np.isin(finals, outcomes))
    rows = res["b_row"].to_numpy()[sel]
    notes: list[str] = []
    out: dict[str, Any] = {
        "at": time.time(), "run_at": (meta.get("last_run") or {}).get("at"),
        "options": {"material": material, "sap_rules": sap_rules, "duplicates": duplicates, "domain": domain,
                    "rule_status": rule_status, "rule_sheets": rule_sheets, "outcomes": outcomes},
        "outcomes": [{"id": o, "label": names[o]["label"], "count": int((finals == o).sum())} for o in names],
        "checked": len(sel), "tables": {}, "own": 0, "results": [], "fields": [], "notes": notes, "material": False,
        "rules": 0, "summary": summarize([]), "missing_fields": {}, "absent_tables": {}, "project_id": "",
        "dup_groups": [],
    }
    records = pd.DataFrame(columns=_RECORD_COLUMNS)
    frames, used = new_record_tables(meta, b, rows, [str(x) for x in b_ids[sel]]) if len(sel) else ({}, [])
    for u in used:
        if not u.get("own"):
            out["tables"].setdefault(u["table"], []).append(u["field"])
    out["own"] = sum(bool(u.get("own")) for u in used)
    if not len(sel):
        notes.append(f"No {' / '.join(names[o]['label'] for o in outcomes)} record: nothing to check.")
    else:
        rules: list[dict[str, Any]] = []
        references: dict[str, pd.DataFrame] = {}
        project_id = project_id or meta.get("project_id") or ""
        if sap_rules:
            try:
                project_id, rules = _rules(project_id, domain, rule_sheets, rule_status, notes)
            except Exception as exc:              # no database: the pre-checks still run
                logger.warning("SAP rules not read for the match checks: %s", exc)
                notes.append(f"The saved SAP rules could not be read ({exc}).")
        out["project_id"] = project_id
        if project_id:
            try:
                references = _references(project_id)
            except Exception as exc:
                logger.warning("config tables not read for the match checks: %s", exc)
        wb = SourceWorkbook(frames, references)
        if references:
            notes.append(f"Config tables used for look-ups: {', '.join(f'{n} ({len(t):,} rows)' for n, t in references.items())}.")
        builder = ResultBuilder(wb)
        if material and find_base_sheet(wb) is None:
            notes.append("Material pre-checks skipped: the records have no material number (MATNR) and material type (MTART).")
        elif material:
            out["material"] = True
            for k, section in enumerate(SECTIONS):
                progress.report(0.05 + 0.25 * k / len(SECTIONS), f"Pre-checks: {section.replace('_', ' ')}")
                run_material_prechecks(wb, builder, [section])
        start = 0.3 if out["material"] else 0.05
        for k in range(0, len(rules), _RULES_PER_STEP):
            progress.report(start + (0.9 - start) * k / len(rules),
                            f"SAP rules {k + 1}-{min(len(rules), k + _RULES_PER_STEP)} of {len(rules)}")
            run_rules(wb, rules[k:k + _RULES_PER_STEP], builder)
        out["rules"] = len(rules)
        for r in builder.results:
            r["rule_ref"] = rule_ref(project_id, r)
        dup_results, dup_records = [], []
        if duplicates:
            progress.report(0.88, "Looking for duplicates among the records")
            dup_results, dup_records, out["dup_groups"] = duplicate_checks(meta, b, rows, [str(x) for x in b_ids[sel]], used)
        progress.report(0.9, "Counting filled values and listing the failing rows")
        results = sorted(builder.results + dup_results,
                         key=lambda r: (_ORDER.get(r["status"], 9), _SEVERITY.get(r["severity"], 9),
                                        -r["error_count"], r["sheet"], r["field"]))
        source_of = {(u["table"], u["field"]): u["from"] for u in used}
        fields = [{"sheet": t, "field": str(c), "from": source_of.get((t, str(c)), ""), **count_column(df[c])}
                  for t, df in frames.items() for c in df.columns[1:]]
        for f in field_summary(fields, results):
            f["rule_ref"] = field_ref(project_id, domain, f["field"])
        listed: dict[tuple[str, str], int] = {}
        recs = []
        sources, lines = b["_source"].to_numpy(), b["_line"].to_numpy()
        for rec in builder.records:
            k = (rec.check_key, rec.bucket)
            if listed.get(k, 0) >= MAX_ROWS_PER_CHECK:
                continue
            listed[k] = listed.get(k, 0) + 1
            pos = rec.row_no - EXCEL_ROW_OFFSET
            r = int(rows[pos])
            recs.append((rec.check_key, rec.bucket, rec.sheet, str(b_ids[sel[pos]]), str(sources[r]), int(lines[r]),
                         rec.value, rec.detail))
        recs += dup_records
        if recs:
            records = pd.DataFrame(recs, columns=_RECORD_COLUMNS)
            order = {r["key"]: k for k, r in enumerate(results)}
            records = records.iloc[np.argsort(records["check_key"].map(order).fillna(1 << 30).to_numpy(), kind="stable")]
            records = records.reset_index(drop=True)
        # rules that could not run: their table is there but a field is not (map it), or the table is not there at all
        missing: dict[str, set[str]] = {}
        absent: dict[str, int] = {}
        for r in results:
            if r["status"] != "not_run" or r["source"] != "rule":
                continue
            if r["sheet"]:
                missing.setdefault(r["sheet"], set()).update(
                    f.strip() for f in r["field"].replace("+", ",").replace("/", ",").split(",")
                    if f.strip() and wb.find_column(r["sheet"], f.strip()) is None)
            else:                                             # "Sheet KNVV is not in this file"
                table = r["reason"].removeprefix("Sheet ").split(" is not")[0].strip() or "?"
                absent[table] = absent.get(table, 0) + 1
        out.update(results=results, fields=fields, summary=summarize(results),
                   missing_fields={t: sorted(fs) for t, fs in missing.items() if fs},
                   absent_tables=dict(sorted(absent.items(), key=lambda x: -x[1])))
    with open(_path(cid), "wb") as fh:
        pickle.dump({**out, "records": records}, fh, protocol=pickle.HIGHEST_PROTOCOL)
    progress.report(1, "Done")
    return _public(out, meta)


def _plain(obj: Any) -> Any:
    """numpy numbers as Python numbers, so the outcome can be sent as JSON."""
    return json.loads(json.dumps(obj, default=lambda v: v.item() if hasattr(v, "item") else str(v)))


def _public(out: dict[str, Any], meta: dict[str, Any]) -> dict[str, Any]:
    """The kept outcome as the page shows it: stale when the match ran again since."""
    return _plain({**{k: v for k, v in out.items() if k != "records"},
                   "stale": out.get("run_at") != (meta.get("last_run") or {}).get("at")})


def _load(cid: str) -> dict[str, Any] | None:
    path = _path(cid)
    if not path.exists():
        return None
    with open(path, "rb") as fh:
        return pickle.load(fh)


def last(cid: str) -> dict[str, Any] | None:
    """The last checks run of a comparison, without its rows."""
    out = _load(cid)
    return None if out is None else _public(out, cm.get(cid))


def records_page(cid: str, check: str, bucket: str = "", offset: int = 0, limit: int = 50) -> dict[str, Any]:
    """The failing rows of one check (or the rows of one count bucket)."""
    out = _load(cid)
    if out is None:
        raise ValueError("Run the checks first.")
    recs = out["records"]
    part = recs[(recs["check_key"] == check) & (recs["bucket"] == bucket)]
    return {"total": len(part), "offset": offset, "limit": limit,
            "rows": _plain(part.iloc[offset:offset + limit].to_dict("records"))}


def stored(cid: str) -> dict[str, Any] | None:
    """The last run with its rows, for the Excel report."""
    out = _load(cid)
    return None if out is None else {**_public(out, cm.get(cid)), "records": out["records"]}
