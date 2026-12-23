"""Exploratory data profiling for Excel/CSV files — pure pandas, no LLM."""

from __future__ import annotations

import html
import io
import re
import zipfile
from concurrent.futures.process import BrokenProcessPool
from datetime import date, datetime
from itertools import groupby
from typing import Any

import numpy as np
import pandas as pd

from app.services import eda_quality, eda_relations, frame_cache, progress, sap_fields
from app.services.eda_quality import shape as _shape
from app.services.parallel import parallel_map, shared_pool, worker_count

_SAMPLE_SIZE = 5000          # values sampled per column for pattern / type inference
_LOW_CARDINALITY = 20        # distinct values at or below this are listed as allowed values
PROMPT_CHAR_LIMIT = 100_000  # whole profile; rule generation sends it in parts, a few columns per AI call

_BOOL_TOKENS = {"x", "y", "n", "yes", "no", "true", "false", "0", "1"}
_DATE_HINT = re.compile(r"^\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}")
_NUMERIC = re.compile(r"^[+-]?\d+(\.\d+)?$")


def _pct(part: int, whole: int) -> float:
    return round(100.0 * part / whole, 2) if whole else 0.0


def _to_py(v: Any) -> Any:
    if isinstance(v, (np.integer,)):
        return int(v)
    if isinstance(v, (np.floating,)):
        return None if np.isnan(v) else round(float(v), 4)
    if isinstance(v, (pd.Timestamp, np.datetime64)):
        return str(pd.Timestamp(v).date())
    return v


def _as_text(series: pd.Series) -> pd.Series:
    """Stringify non-null values; integral floats lose their trailing '.0'."""
    def conv(v: Any) -> str:
        if isinstance(v, float) and v.is_integer():
            return str(int(v))
        if isinstance(v, datetime):
            v = pd.Timestamp(v)
            return v.strftime("%Y-%m-%d") if v == v.normalize() else v.isoformat(sep=" ")
        if isinstance(v, date):
            return v.isoformat()
        return str(v)
    return series.map(conv)


def _infer_type(raw: pd.Series, text: pd.Series) -> str:
    if text.empty:
        return "empty"
    if pd.api.types.is_bool_dtype(raw):
        return "boolean"
    if pd.api.types.is_datetime64_any_dtype(raw):
        return "date"
    sample = text.head(_SAMPLE_SIZE)
    lowered = set(sample.str.strip().str.lower().unique())
    if lowered <= _BOOL_TOKENS and len(lowered) <= 3:
        return "flag"
    if sample.str.match(_NUMERIC).all():
        if (sample.str.len() > 1).any() and sample.str.match(r"^0\d").any():
            return "numeric code"  # leading zeros → identifier, not a quantity
        return "integer" if not sample.str.contains(r"\.").any() else "decimal"
    if sample.str.match(_DATE_HINT).mean() > 0.9:
        parsed = pd.to_datetime(sample, errors="coerce", format="mixed", dayfirst=False)
        if parsed.notna().mean() > 0.9:
            return "date"
    if sample.str.match(r"^[A-Za-z0-9_\-/]+$").all() and sample.str.len().max() <= 40:
        return "code"
    return "text"


def _profile_column(name: str, raw: pd.Series, total_rows: int) -> dict[str, Any]:
    cleaned = raw.map(lambda v: np.nan if isinstance(v, str) and not v.strip() else v)
    non_null = cleaned.dropna()
    text = _as_text(non_null)
    col_type = _infer_type(non_null, text)

    distinct = int(text.nunique())
    profile: dict[str, Any] = {
        "name": str(name),
        "mandatory_marker": "*" in str(name),
        "type": col_type,
        "non_null": int(len(non_null)),
        "null_count": int(total_rows - len(non_null)),
        "null_pct": _pct(total_rows - len(non_null), total_rows),
        "distinct": distinct,
        "distinct_pct": _pct(distinct, len(non_null)),
        "is_unique": bool(len(non_null) > 0 and distinct == len(non_null)),
    }
    if text.empty:
        profile["checks"] = ["Column is completely empty"]
        return profile

    lengths = text.str.len()
    profile["min_len"] = int(lengths.min())
    profile["max_len"] = int(lengths.max())

    vc = text.value_counts()
    profile["top_values"] = [{"value": v, "count": int(c)} for v, c in vc.head(10).items()]
    if distinct <= _LOW_CARDINALITY:
        profile["allowed_values"] = list(vc.index)

    shapes = eda_quality.map_text(text.head(_SAMPLE_SIZE), _shape).value_counts()
    sampled = int(shapes.sum())
    profile["patterns"] = [{"pattern": p, "pct": _pct(int(c), sampled)} for p, c in shapes.head(5).items()]

    if col_type in ("integer", "decimal"):
        nums = pd.to_numeric(text, errors="coerce").dropna()
        if not nums.empty:
            profile.update(min=_to_py(nums.min()), max=_to_py(nums.max()),
                           mean=_to_py(nums.mean()), negatives=int((nums < 0).sum()))
    elif col_type == "date":
        dates = pd.to_datetime(non_null if pd.api.types.is_datetime64_any_dtype(non_null) else text,
                               errors="coerce", format="mixed")
        dates = dates.dropna()
        if not dates.empty:
            profile.update(min=_to_py(dates.min()), max=_to_py(dates.max()))

    profile["issues"] = []  # filled from the normalization findings in _analyze_column
    profile["checks"] = _suggest_checks(profile)
    return profile


def _quote(value: Any) -> str:
    return "'" + str(value).replace("'", "") + "'"


def _shape_regex(shape: str) -> str:
    """Regular expression for a shape such as AA99-999."""
    parts = []
    for ch, run in groupby(shape):
        n = len(list(run))
        token = {"9": "[0-9]", "A": "[A-Z]", "a": "[a-z]"}.get(ch, re.escape(ch))
        parts.append(token + (f"{{{n}}}" if n > 1 else ""))
    return "^" + "".join(parts) + "$"


def _suggest_checks(p: dict[str, Any]) -> list[str]:
    """Rule candidates from the data and the SAP field, written as conditions the rule runner can execute."""
    checks: list[str] = []
    field = sap_fields.lookup(p["name"])
    if p["mandatory_marker"] or p["null_pct"] <= 1:
        checks.append("NOT NULL")
    if p["is_unique"] and p["non_null"] > 1 and p["type"] not in ("date", "decimal"):
        checks.append("UNIQUE")
    if field and field.length:
        if field.kind != "FLAG":
            checks.append(f"LENGTH <= {field.length}")
    elif p.get("min_len") == p.get("max_len") and p["type"] in ("code", "numeric code", "integer"):
        checks.append(f"LENGTH = {p['min_len']}")
    # Values the SAP field cannot hold are errors to report, not values to allow
    values = [v for v in map(str, p.get("allowed_values", []))
              if not field or ((not field.length or len(v) <= field.length) and (field.kind != "CODE" or v == v.upper()))]
    if field and field.check_table:
        checks.append(f"EXISTS IN {field.check_table}")
    if field and field.kind == "FLAG" or p["type"] == "flag":
        checks.append("IN (" + ", ".join(map(_quote, ["X"] if field and field.kind == "FLAG" else values)) + ")")
    elif values and not p["is_unique"] and p["type"] in ("code", "numeric code", "integer", "text") and p["non_null"] >= 20:
        checks.append("IN (" + ", ".join(map(_quote, values)) + ")")
    pattern = (p.get("patterns") or [{}])[0]
    if pattern.get("pct", 0) >= 95 and p["type"] in ("code", "numeric code") and "…" not in pattern["pattern"] and not values:
        checks.append(f"REGEX MATCH {_shape_regex(pattern['pattern'])}")
    if (field and field.kind == "QUAN") or p["type"] == "decimal":
        if not p.get("negatives"):
            checks.append(">= 0")
    if (field and field.kind == "DATE") or p["type"] == "date":
        checks.append("IS_VALID_DATE")
    return checks


def _analyze_column(task: tuple[str, str, pd.Series, int]) -> tuple[dict[str, Any], list[dict[str, Any]], dict[str, Any]]:
    """Profile and quality findings of one column; runs in a worker process for large sheets."""
    sheet, name, values, rows = task
    profile = _profile_column(name, values, rows)
    findings, meta = eda_quality.column_findings(sheet, profile["name"], values)
    profile["issues"] = [f"{f['issue']} ({f['count']:,}, e.g. {f['examples'][0]['value']})" for f in findings]
    return profile, findings, meta


def _kept_columns(df: pd.DataFrame) -> list[str]:
    return [c for c in df.columns if not str(c).startswith("Unnamed:") or df[c].notna().any()]


def _scope_note(df: pd.DataFrame) -> str:
    for v in df.head(10).values.ravel():
        if not isinstance(v, str):
            continue
        low = v.lower()
        if "not in-scope" in low or "not in scope" in low or "out of scope" in low:
            return v.strip()
    return ""


def _sheet_checks(task: tuple[str, pd.DataFrame, set[str]]) -> dict[str, Any]:
    """Checks over whole rows of one sheet (duplicates, keys, relations); runs in a worker process for large files."""
    name, df, code_like_fields = task
    key_columns, key_source, missing_key_fields = eda_quality.primary_key_columns(name, df, code_like_fields)
    key_findings, duplicate_key_rows, duplicate_keys = eda_quality.duplicate_key_findings(
        name, df, key_columns, sap_table_key=key_source == "SAP table definition",
    )
    business_findings, duplicate_business_keys = eda_quality.potential_business_duplicate_findings(name, df)
    row_findings = eda_quality.row_findings(name, df)
    relation_findings, relations = eda_relations.analyze(name, df, key_columns)
    return {
        "dup_rows": int(df.duplicated().sum()) if len(df) else 0,
        "key_columns": key_columns, "key_source": key_source, "missing_key_fields": missing_key_fields,
        "key_findings": key_findings, "duplicate_key_rows": duplicate_key_rows, "duplicate_keys": duplicate_keys,
        "business_findings": business_findings, "duplicate_business_keys": duplicate_business_keys,
        "row_findings": row_findings, "relation_findings": relation_findings, "relations": relations,
        "scope_note": _scope_note(df),
    }


def _profile_sheet(
    name: str, df: pd.DataFrame, meta: dict[str, Any], column_meta: dict[tuple[str, str], dict[str, Any]],
) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    """One sheet in this process (profile_file does the same for all sheets with shared workers)."""
    columns, found, code_like = [], [], set()
    for prof, col_findings, col_meta in map(_analyze_column, ((name, c, df[c], len(df)) for c in _kept_columns(df))):
        columns.append(prof)
        column_meta[(name, prof["name"])] = col_meta
        if col_meta["code_like"]:
            code_like.add(prof["name"])
        found.extend(col_findings)
    return _sheet_result(name, df, meta, columns, found, _sheet_checks((name, df, code_like)))


def _sheet_result(
    name: str, df: pd.DataFrame, meta: dict[str, Any], columns: list[dict[str, Any]],
    column_findings: list[dict[str, Any]], checks: dict[str, Any],
) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    rows = len(df)
    findings = list(column_findings)
    for finding in checks["key_findings"]:
        key_issue = f"{finding['issue']} ({finding['count']:,} rows)"
        for prof in columns:
            if prof["name"] in finding["column"].split(" + "):
                prof["issues"].append(key_issue)
                prof["is_key_column"] = True
    findings.extend(checks["key_findings"])
    findings.extend(checks["business_findings"])
    findings.extend(checks["row_findings"])
    findings.extend(checks["relation_findings"])

    return {
        "name": name,
        "rows": rows,
        "column_count": len(columns),
        "duplicate_rows": checks["dup_rows"],
        "duplicate_key_rows": checks["duplicate_key_rows"],
        "duplicate_keys": checks["duplicate_keys"],
        "duplicate_business_keys": checks["duplicate_business_keys"],
        "finding_count": len(findings),
        "empty_columns": [c["name"] for c in columns if c["type"] == "empty"],
        "mandatory_columns": [c["name"] for c in columns if c["mandatory_marker"]],
        "primary_key_columns": checks["key_columns"],
        "relations": checks["relations"],
        "primary_key_source": checks["key_source"],
        "primary_key_missing_fields": checks["missing_key_fields"],
        "unique_key_candidates": [c["name"] for c in columns
                                  if c["is_unique"] and c["non_null"] == rows and rows > 1
                                  and c["type"] in ("code", "numeric code", "integer")],
        "tab_color": meta.get("tab_color", ""),
        "header_colors": meta.get("header_colors", {}),
        "scope_note": checks["scope_note"],
        "columns": columns,
    }, findings


_TECH_HEADER = re.compile(r"^[A-Z][A-Z0-9_/]*\*?$")
# keep_default_na=False so texts like "NULL", "N/A" and "NA" stay visible instead of being read as blanks
_READ_OPTS: dict[str, Any] = {"dtype": object, "keep_default_na": False, "na_values": [""]}


def _looks_like_label(value: Any) -> bool:
    return isinstance(value, str) and bool(re.search(r"[a-z]", value)) and len(value.strip()) > 2


def has_label_row(df: pd.DataFrame) -> bool:
    """True when the row right under technical SAP headers holds field descriptions, not data.

    SAP extracts often carry MATNR | MTART in row 1 and "Material Number | Material Type" in row 2.
    """
    if len(df) < 2 or df.shape[1] < 2 or df.index[0] != 0:
        return False
    headers = [str(c).strip() for c in df.columns]
    if sum(bool(_TECH_HEADER.match(h)) for h in headers) < 0.8 * len(headers):
        return False
    first = [v for v in df.iloc[0] if pd.notna(v) and str(v).strip()]
    if len(first) < 2 or sum(map(_looks_like_label, first)) < 0.8 * len(first):
        return False
    following = [v for v in df.iloc[1:21].to_numpy().ravel() if pd.notna(v) and str(v).strip()]
    return bool(following) and sum(map(_looks_like_label, following)) < 0.4 * len(following)


def load_frames(content: bytes, filename: str) -> tuple[dict[str, pd.DataFrame], set[str]]:
    """Read every sheet; return (frames, names of sheets whose description row was removed).

    The index is preserved, so Excel row == index + 2 for every remaining row.
    """
    suffix = "." + filename.lower().rpartition(".")[2]
    return frame_cache.cached(content, suffix, lambda: _read_frames(content, filename))


def _read_frames(content: bytes, filename: str) -> tuple[dict[str, pd.DataFrame], set[str]]:
    lower = filename.lower()
    if lower.endswith((".xlsx", ".xls")):
        # dtype=object keeps raw cell values, so text codes like "0000100001" keep leading zeros
        try:
            frames = pd.read_excel(io.BytesIO(content), sheet_name=None, engine="calamine", **_READ_OPTS)
        except Exception:
            frames = pd.read_excel(io.BytesIO(content), sheet_name=None, **_READ_OPTS)
        if lower.endswith(".xlsx"):
            _restore_excel_errors(content, frames)
    elif lower.endswith(".csv"):
        frames = {"Sheet1": pd.read_csv(io.BytesIO(content), dtype=str, keep_default_na=False, na_values=[""])}
    else:
        raise ValueError("Unsupported file format. Upload CSV or Excel (.xlsx/.xls).")

    cleaned: dict[str, pd.DataFrame] = {}
    label_rows: set[str] = set()
    for n, df in frames.items():
        df = df.dropna(how="all")
        df.columns = [str(c) for c in df.columns]
        if has_label_row(df):
            df = df.iloc[1:]
            label_rows.add(str(n))
        cleaned[str(n)] = df
    return cleaned, label_rows


# Progress bar: share and speed of the steps that cannot report from inside, measured on a 98 MB workbook
_READ_SHARE = 0.48
READ_SECONDS_PER_MB = 1.2
# profiling costs ~8 µs a cell; starting workers on Windows takes ~2 s, so they pay off from about 4 s of work
_PARALLEL_FROM_CELLS = 500_000
_SEND_CELLS = 1_000_000       # larger sheets are not copied into a worker for the whole-row checks
_CROSS_FROM = 0.93             # after it: columns shared by several sheets are compared
_COLUMN_SHARE = 0.75           # of the profiling after reading: column checks, then whole-row checks
_SECONDS_BEFORE, _SECONDS_COLUMNS, _SECONDS_AFTER, _SECONDS_RELATIONS = 4e-7, 3.2e-6, 1.5e-7, 5e-7    # per cell
_AHEAD = 6                     # columns finish in groups, so the bar moves on towards the next few


def _all_sheet_checks(
    cleaned: dict[str, pd.DataFrame], code_like: dict[str, set[str]], pool: Any, work_cells: float,
) -> dict[str, dict[str, Any]]:
    """Whole-row checks of every sheet. Sheets up to _SEND_CELLS go to the workers while this process does the
    larger ones itself: a large sheet would have to be copied whole into a worker, which costs memory and time."""
    seconds = work_cells * (_SECONDS_AFTER + _SECONDS_RELATIONS + _SECONDS_BEFORE)
    progress.report(0, "Looking for duplicates and comparing columns", 1, seconds)
    futures: dict[str, Any] = {}
    if pool is not None and len(cleaned) > 1:
        for n, df in cleaned.items():
            if df.size <= _SEND_CELLS:
                try:
                    futures[n] = pool.submit(_sheet_checks, (n, df, code_like[n]))
                except (BrokenProcessPool, RuntimeError, OSError):
                    break
    results: dict[str, dict[str, Any]] = {}
    for n, df in cleaned.items():
        if n not in futures:
            results[n] = _sheet_checks((n, df, code_like[n]))
            progress.report(len(results) / len(cleaned), f'Sheet "{n}": duplicates and relations checked', 1,
                            seconds * (len(cleaned) - len(results)) / len(cleaned))
    for n, future in futures.items():
        try:
            results[n] = future.result()
        except BrokenProcessPool:
            results[n] = _sheet_checks((n, cleaned[n], code_like[n]))
        progress.report(len(results) / len(cleaned), f'Sheet "{n}": duplicates and relations checked', 1,
                        seconds * (len(cleaned) - len(results)) / len(cleaned))
    return {n: results[n] for n in cleaned}


def profile_file(content: bytes, filename: str, sheet_metadata: dict[str, Any] | None = None) -> dict[str, Any]:
    """Profile every sheet. All sheets share one set of worker processes, sized by the cells of the whole file:
    first every column of every sheet is checked, then the whole-row checks of every sheet."""
    sheet_metadata = sheet_metadata or {}
    progress.report(0, "Reading the file", _READ_SHARE, len(content) / 2**20 * READ_SECONDS_PER_MB)
    cleaned, label_rows = load_frames(content, filename)
    cells = sum(df.size for df in cleaned.values()) or 1
    kept = {n: _kept_columns(df) for n, df in cleaned.items()}
    total_columns = sum(len(k) for k in kept.values()) or 1
    workers = worker_count(cells, _PARALLEL_FROM_CELLS)
    speed = max(1, workers)

    column_meta: dict[tuple[str, str], dict[str, Any]] = {}
    columns: dict[str, list[dict[str, Any]]] = {n: [] for n in cleaned}
    column_findings: dict[str, list[dict[str, Any]]] = {n: [] for n in cleaned}
    code_like: dict[str, set[str]] = {n: set() for n in cleaned}
    tasks = ((n, c, df[c], len(df)) for n, df in cleaned.items() for c in kept[n])
    per_column = cells * _SECONDS_COLUMNS / total_columns / speed
    with progress.part(_READ_SHARE, 1), shared_pool(workers) as pool:
        progress.report(0, f"Checking {total_columns:,} columns in {len(cleaned)} sheet(s)",
                        _COLUMN_SHARE * min(total_columns, _AHEAD) / total_columns, per_column * min(total_columns, _AHEAD))
        done = 0
        with progress.part(0, _COLUMN_SHARE):
            owners = (n for n in cleaned for _ in kept[n])
            for n, (prof, found, meta) in zip(owners, parallel_map(_analyze_column, tasks, workers, pool)):
                columns[n].append(prof)
                column_meta[(n, prof["name"])] = meta
                if meta["code_like"]:
                    code_like[n].add(prof["name"])
                column_findings[n].extend(found)
                done += 1
                progress.report(done / total_columns, f'Sheet "{n}": checked column {done:,} of {total_columns:,}',
                                min(total_columns, done + _AHEAD) / total_columns, per_column * _AHEAD)
        with progress.part(_COLUMN_SHARE, _CROSS_FROM):
            checks = _all_sheet_checks(cleaned, code_like, pool, cells / speed)

    sheets: list[dict[str, Any]] = []
    findings: list[dict[str, Any]] = []
    for n, df in cleaned.items():
        sheet, sheet_findings = _sheet_result(n, df, sheet_metadata.get(n, {}), columns[n],
                                              column_findings[n], checks[n])
        sheet["label_row_skipped"] = n in label_rows
        sheets.append(sheet)
        findings.extend(sheet_findings)
    def compared(done: int, total: int, column: str) -> None:
        progress.report(done / total, f'Comparing sheets: column "{column}" ({done + 1:,} of {total:,})', (done + 1) / total)

    with progress.part(_READ_SHARE + (1 - _READ_SHARE) * _CROSS_FROM, 1):
        progress.report(0, "Comparing columns that appear in several sheets", 1)
        findings.extend(eda_quality.cross_sheet_findings(cleaned, sheets, column_meta, compared))
    findings.sort(key=lambda f: (eda_quality.SEVERITY_ORDER.get(f["severity"], 9), f["sheet"], f["column"]))
    for sheet in sheets:
        sheet["finding_count"] = sum(1 for f in findings if f["sheet"] == sheet["name"])

    return {
        "filename": filename,
        "sheet_count": len(sheets),
        "total_rows": sum(s["rows"] for s in sheets),
        "total_columns": sum(s["column_count"] for s in sheets),
        "sheets": sheets,
        "quality": {"summary": eda_quality.summarize(findings), "findings": findings},
    }


def duplicate_combinations(
    source: bytes | dict[str, pd.DataFrame], filename: str, sheet_name: str, fields: list[str],
) -> dict[str, Any]:
    """Find exact duplicate combinations for user-selected key fields in a file or its loaded sheets."""
    if not fields or any(not field.strip() for field in fields):
        raise ValueError("Select at least one key field.")
    if len(set(fields)) != len(fields):
        raise ValueError("A key field can only be selected once.")

    frames = source if isinstance(source, dict) else load_frames(source, filename)[0]
    if sheet_name not in frames:
        raise ValueError(f"Could not read sheet '{sheet_name}': it is not in this file.")
    df = frames[sheet_name]
    missing = [field for field in fields if field not in df.columns]
    if missing:
        raise ValueError(f"Selected key field(s) not found in sheet '{sheet_name}': {', '.join(missing)}")

    key_data = eda_quality.trimmed(df[fields])
    complete = key_data.notna().all(axis=1)
    for field in fields:
        complete &= ~key_data[field].map(
            lambda value: isinstance(value, str) and not value.strip()
        )
    duplicate_mask = complete & key_data.duplicated(keep=False)
    duplicate_data = key_data.loc[duplicate_mask]
    groups: list[dict[str, Any]] = []

    if not duplicate_data.empty:
        for key, group in duplicate_data.groupby(fields, sort=False, dropna=False):
            key_values = key if isinstance(key, tuple) else (key,)
            display_values = []
            for value in key_values:
                if isinstance(value, float) and value.is_integer():
                    display_values.append(str(int(value)))
                else:
                    display_values.append(str(value))
            groups.append({
                "key": " | ".join(
                    f"{field}={value}" for field, value in zip(fields, display_values)
                ),
                "count": len(group),
                "rows": [int(index) + 2 for index in group.index[:50]],
                "rows_truncated": len(group) > 50,
            })

    return {
        "sheet": sheet_name,
        "fields": fields,
        "duplicate_group_count": len(groups),
        "affected_row_count": int(duplicate_mask.sum()),
        "duplicate_groups": groups[:500],
        "groups_truncated": len(groups) > 500,
    }


_ERROR_CELL = re.compile(r'<c\b[^>]*?\br="([A-Z]+)(\d+)"[^>]*?\bt="e"[^>]*>.*?<v>([^<]*)</v>', re.S)
_ERROR_CELL_ALT = re.compile(r'<c\b[^>]*?\bt="e"[^>]*?\br="([A-Z]+)(\d+)"[^>]*>.*?<v>([^<]*)</v>', re.S)


def _col_index(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def _attr(tag: str, name: str) -> str:
    m = re.search(rf'\s{re.escape(name)}="([^"]*)"', tag)
    return m.group(1) if m else ""


def _restore_excel_errors(content: bytes, frames: dict[str, pd.DataFrame]) -> None:
    """Excel readers turn error cells (#N/A, #REF!, …) into blanks; put the error text back so it gets reported."""
    try:
        with zipfile.ZipFile(io.BytesIO(content)) as z:
            wb_xml = z.read("xl/workbook.xml").decode("utf-8", "ignore")
            rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8", "ignore")
            targets = {_attr(tag, "Id"): _attr(tag, "Target") for tag in re.findall(r"<Relationship\b[^>]*>", rels)}
            sheets = [(_attr(tag, "name"), _attr(tag, "r:id")) for tag in re.findall(r"<sheet\b[^>]*>", wb_xml)]
            for name, rid in sheets:
                df = frames.get(html.unescape(name))
                target = targets.get(rid, "")
                if df is None or not target:
                    continue
                path = target.lstrip("/") if target.startswith("/") else f"xl/{target}"
                xml = z.read(path).decode("utf-8", "ignore")
                if 't="e"' not in xml:
                    continue
                for rx in (_ERROR_CELL, _ERROR_CELL_ALT):
                    for col_letters, row_no, value in rx.findall(xml):
                        r, c = int(row_no) - 2, _col_index(col_letters)  # row 1 is the header
                        if 0 <= r < len(df) and 0 <= c < df.shape[1] and pd.isna(df.iat[r, c]):
                            df.iat[r, c] = html.unescape(value)
    except (KeyError, zipfile.BadZipFile):
        return


def prompt_header(profile: dict[str, Any]) -> str:
    text = (
        f"DATA PROFILE computed from every row of the actual file: {profile['filename']}\n"
        "One line per column: name | SAP meaning [table, type and length, check table] | observed type | filled % | "
        "distinct values | text length | patterns (9=digit, A=upper case, a=lower case) | range | values with their share "
        "of filled rows | ISSUES found | CHECKS = candidate conditions."
    )
    cross = [f for f in profile.get("quality", {}).get("findings", [])
             if f["category"] in ("Cross-sheet mismatch", "Referential mismatch")]
    if cross:
        text += "\nCROSS-SHEET FINDINGS (add referential/consistency rules for these):\n" + "\n".join(
            f"* [{f['severity'].upper()}] {f['sheet']}.{f['column']}: {f['issue']} ({f['count']:,})" for f in cross[:15]
        )
    return text


def _sap_meaning(name: str) -> str:
    field = sap_fields.lookup(name)
    if not field:
        return ""
    kind = {"CODE": "code", "FLAG": "flag X/blank", "QUAN": "quantity", "DATE": "date"}.get(field.kind, "text")
    facts = [field.table, f"{kind} {field.length}" if field.length > 1 else kind]
    if field.check_table:
        facts.append(f"check table {field.check_table}")
    return f"{field.label} [{', '.join(facts)}]"


def _share(count: int, whole: int) -> str:
    pct = 100.0 * count / whole if whole else 0
    return f"{pct:.0f}%" if pct >= 1 else f"{count}x"


def _column_line(c: dict[str, Any]) -> str:
    parts = [f"- {c['name']}", _sap_meaning(c["name"]), c["type"], f"filled {100 - c['null_pct']:.4g}%",
             f"{c['distinct']:,} distinct" + (" (unique)" if c["is_unique"] else "")]
    if "min_len" in c:
        parts.append(f"length {c['min_len']}" if c["min_len"] == c["max_len"] else f"length {c['min_len']}-{c['max_len']}")
    if c.get("patterns") and c["type"] not in ("decimal", "date", "flag"):
        parts.append("patterns " + ", ".join(f"{p['pattern']} {p['pct']:.0f}%" for p in c["patterns"][:3] if p["pct"] >= 1))
    if "min" in c:
        parts.append(f"range {c['min']}..{c['max']}")
    top = c.get("top_values") or []
    if "allowed_values" in c and not c["is_unique"]:
        shown = [f"{str(t['value'])[:30]} {_share(t['count'], c['non_null'])}" for t in top]
        rest = [str(v) for v in c["allowed_values"][len(shown):]]
        parts.append("values: " + ", ".join(shown + rest))
    elif top:
        parts.append("e.g. " + ", ".join(str(t["value"])[:30] for t in top[:4]))
    if c.get("issues"):
        parts.append("ISSUES: " + "; ".join(c["issues"]))
    if checks := _suggest_checks(c):
        parts.append("CHECKS: " + "; ".join(checks))
    return " | ".join(p for p in parts if p).replace("\n", " ")


def sheet_prompt_block(s: dict[str, Any]) -> str:
    """Text of one sheet. Lines starting with "- " are columns; rule generation splits the block at them."""
    head = f'### Sheet "{s["name"]}" — {s["rows"]:,} rows × {s["column_count"]} columns'
    if s["tab_color"]:
        head += f" [TAB COLOR: {s['tab_color']}]"
    lines = [head]
    if s["scope_note"]:
        lines.append(f"Scope note in data: \"{s['scope_note']}\"")
    if s["mandatory_columns"]:
        lines.append("Mandatory (*) columns: " + ", ".join(s["mandatory_columns"]))
    if s.get("primary_key_columns"):
        lines.append(f"Key: {' + '.join(s['primary_key_columns'])} ({s.get('duplicate_key_rows', 0):,} rows with a duplicate key)")
    elif s["unique_key_candidates"]:
        lines.append("Unique key candidates: " + ", ".join(s["unique_key_candidates"]))
    if s["duplicate_rows"]:
        lines.append(f"Duplicate rows: {s['duplicate_rows']:,}")
    if s["empty_columns"]:
        lines.append("Completely empty columns (no rules needed): " + ", ".join(s["empty_columns"]))
    if s.get("relations"):
        lines.append("RELATIONSHIPS found between columns (with a condition where one applies):")
        lines += [f"* {r['text']}" + (f" → {r['condition']}" if r["condition"] else "") for r in s["relations"]]
    lines += [_column_line(c) for c in s["columns"] if c["type"] != "empty"]
    return "\n".join(lines)


def build_prompt_context(profile: dict[str, Any], sheet_names: list[str] | None = None) -> str:
    """Compact, LLM-ready text summary of the profile (optionally limited to some sheets)."""
    sheets = [s for s in profile["sheets"] if not sheet_names or s["name"] in sheet_names]
    text = "\n\n".join([prompt_header(profile), *(sheet_prompt_block(s) for s in sheets)])
    return truncate_context(text)


def truncate_context(text: str) -> str:
    if len(text) > PROMPT_CHAR_LIMIT:
        text = text[:PROMPT_CHAR_LIMIT].rsplit("\n", 1)[0] + "\n… (profile truncated — select fewer sheets for full detail)"
    return text
