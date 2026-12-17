"""Exploratory data profiling for Excel/CSV files — pure pandas, no LLM."""

from __future__ import annotations

import html
import io
import re
import zipfile
from datetime import date, datetime
from typing import Any

import numpy as np
import pandas as pd

from app.services import eda_quality
from app.services.eda_quality import shape as _shape

_SAMPLE_SIZE = 5000          # values sampled per column for pattern / type inference
_LOW_CARDINALITY = 20        # distinct values at or below this are listed as allowed values
PROMPT_CHAR_LIMIT = 24000    # keeps the LLM prompt within a safe token budget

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

    shapes = text.head(_SAMPLE_SIZE).map(_shape).value_counts()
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

    profile["issues"] = []  # filled from the normalization findings in _profile_sheet
    profile["checks"] = _suggest_checks(profile)
    return profile


def _suggest_checks(p: dict[str, Any]) -> list[str]:
    """Heuristic rule candidates derived from the observed data."""
    checks: list[str] = []
    if p["mandatory_marker"] or p["null_count"] == 0:
        checks.append("NOT NULL" + (" (header marked *)" if p["mandatory_marker"] else " (0% nulls observed)"))
    if p["is_unique"] and p["non_null"] > 1:
        checks.append("UNIQUE (all values distinct)")
    if p.get("min_len") == p.get("max_len") and p["type"] in ("code", "numeric code", "integer"):
        checks.append(f"FIXED LENGTH = {p['min_len']}")
    elif "max_len" in p and p["type"] in ("code", "text", "numeric code"):
        checks.append(f"MAX LENGTH <= {p['max_len']}")
    if "allowed_values" in p and not p["is_unique"]:
        vals = p["allowed_values"][:15]
        checks.append("VALUE IN (" + ", ".join(vals) + (", …" if len(p["allowed_values"]) > 15 else "") + ")")
    if p.get("patterns") and p["patterns"][0]["pct"] >= 95 and p["type"] in ("code", "numeric code"):
        checks.append(f"PATTERN {p['patterns'][0]['pattern']} (9=digit, A=upper, a=lower)")
    if p["type"] in ("integer", "decimal") and "min" in p:
        checks.append(f"RANGE {p['min']} .. {p['max']}" + (" (non-negative)" if not p.get("negatives") else ""))
    if p["type"] == "date" and "min" in p:
        checks.append(f"VALID DATE between {p['min']} and {p['max']}")
    if p["type"] == "flag":
        checks.append("FLAG VALUE IN (" + ", ".join(p.get("allowed_values", [])) + ")")
    return checks


def _profile_sheet(
    name: str, df: pd.DataFrame, meta: dict[str, Any], column_meta: dict[tuple[str, str], dict[str, Any]],
) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    rows = len(df)
    kept = [c for c in df.columns if not str(c).startswith("Unnamed:") or df[c].notna().any()]
    columns = [_profile_column(c, df[c], rows) for c in kept]
    dup_rows = int(df.duplicated().sum()) if rows else 0

    findings: list[dict[str, Any]] = []
    code_like_fields: set[str] = set()
    for c, prof in zip(kept, columns):
        col_findings, col_meta = eda_quality.column_findings(name, prof["name"], df[c])
        column_meta[(name, prof["name"])] = col_meta
        prof["issues"] = [f"{f['issue']} ({f['count']})" for f in col_findings]
        if col_meta["code_like"]:
            code_like_fields.add(prof["name"])
        findings.extend(col_findings)

    key_columns, key_source, missing_key_fields = eda_quality.primary_key_columns(
        name, df, code_like_fields,
    )
    key_findings, duplicate_key_rows, duplicate_keys = eda_quality.duplicate_key_findings(
        name, df, key_columns, sap_table_key=key_source == "SAP table definition",
    )
    if key_findings:
        for finding in key_findings:
            key_issue = f"{finding['issue']} ({finding['count']:,} rows)"
            for prof in columns:
                if prof["name"] in finding["column"].split(" + "):
                    prof["issues"].append(key_issue)
                    prof["is_key_column"] = True
        findings.extend(key_findings)

    business_findings, duplicate_business_keys = eda_quality.potential_business_duplicate_findings(name, df)
    findings.extend(business_findings)

    findings.extend(eda_quality.row_findings(name, df))

    scope_note = ""
    for v in df.head(10).values.ravel():
        if not isinstance(v, str):
            continue
        low = v.lower()
        if "not in-scope" in low or "not in scope" in low or "out of scope" in low:
            scope_note = v.strip()
            break

    return {
        "name": name,
        "rows": rows,
        "column_count": len(columns),
        "duplicate_rows": dup_rows,
        "duplicate_key_rows": duplicate_key_rows,
        "duplicate_keys": duplicate_keys,
        "duplicate_business_keys": duplicate_business_keys,
        "finding_count": len(findings),
        "empty_columns": [c["name"] for c in columns if c["type"] == "empty"],
        "mandatory_columns": [c["name"] for c in columns if c["mandatory_marker"]],
        "primary_key_columns": key_columns,
        "primary_key_source": key_source,
        "primary_key_missing_fields": missing_key_fields,
        "unique_key_candidates": [c["name"] for c in columns
                                  if c["is_unique"] and c["non_null"] == rows and rows > 1
                                  and c["type"] in ("code", "numeric code", "integer")],
        "tab_color": meta.get("tab_color", ""),
        "header_colors": meta.get("header_colors", {}),
        "scope_note": scope_note,
        "columns": columns,
    }, findings


def profile_file(content: bytes, filename: str, sheet_metadata: dict[str, Any] | None = None) -> dict[str, Any]:
    sheet_metadata = sheet_metadata or {}
    lower = filename.lower()
    if lower.endswith((".xlsx", ".xls")):
        # dtype=object keeps raw cell values, so text codes like "0000100001" keep leading zeros
        try:
            frames = pd.read_excel(io.BytesIO(content), sheet_name=None, engine="calamine", dtype=object)
        except Exception:
            frames = pd.read_excel(io.BytesIO(content), sheet_name=None, dtype=object)
        if lower.endswith(".xlsx"):
            _restore_excel_errors(content, frames)
    elif lower.endswith(".csv"):
        # keep_default_na=False so placeholders like "N/A"/"NULL" stay visible to the quality checks
        frames = {"Sheet1": pd.read_csv(io.BytesIO(content), dtype=str, keep_default_na=False, na_values=[""])}
    else:
        raise ValueError("Unsupported file format. Upload CSV or Excel (.xlsx/.xls).")

    cleaned: dict[str, pd.DataFrame] = {}
    for n, df in frames.items():
        df = df.dropna(how="all")
        df.columns = [str(c) for c in df.columns]
        cleaned[str(n)] = df

    column_meta: dict[tuple[str, str], dict[str, Any]] = {}
    sheets: list[dict[str, Any]] = []
    findings: list[dict[str, Any]] = []
    for n, df in cleaned.items():
        sheet, sheet_findings = _profile_sheet(n, df, sheet_metadata.get(n, {}), column_meta)
        sheets.append(sheet)
        findings.extend(sheet_findings)
    findings.extend(eda_quality.cross_sheet_findings(cleaned, sheets, column_meta))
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
    content: bytes, filename: str, sheet_name: str, fields: list[str],
) -> dict[str, Any]:
    """Find exact duplicate combinations for user-selected key fields."""
    if not fields or any(not field.strip() for field in fields):
        raise ValueError("Select at least one key field.")
    if len(set(fields)) != len(fields):
        raise ValueError("A key field can only be selected once.")

    lower = filename.lower()
    if lower.endswith((".xlsx", ".xls")):
        try:
            df = pd.read_excel(
                io.BytesIO(content), sheet_name=sheet_name, engine="calamine", dtype=object,
            )
        except Exception as calamine_error:
            try:
                df = pd.read_excel(io.BytesIO(content), sheet_name=sheet_name, dtype=object)
            except Exception as exc:
                raise ValueError(f"Could not read sheet '{sheet_name}': {exc}") from calamine_error
        if lower.endswith(".xlsx"):
            _restore_excel_errors(content, {sheet_name: df})
    elif lower.endswith(".csv"):
        if sheet_name != "Sheet1":
            raise ValueError("CSV files only contain the 'Sheet1' sheet.")
        df = pd.read_csv(
            io.BytesIO(content), dtype=str, keep_default_na=False, na_values=[""],
        )
    else:
        raise ValueError("Unsupported file format. Upload CSV or Excel (.xlsx/.xls).")

    df.columns = [str(column) for column in df.columns]
    missing = [field for field in fields if field not in df.columns]
    if missing:
        raise ValueError(f"Selected key field(s) not found in sheet '{sheet_name}': {', '.join(missing)}")

    key_data = df[fields]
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
        f"DATA PROFILE (computed locally from the actual file, no AI) — file: {profile['filename']}\n"
        "Legend: type | null % | distinct count | length | dominant pattern "
        "(9=digit, A=upper, a=lower) | observed values | data issues."
    )
    cross = [f for f in profile.get("quality", {}).get("findings", [])
             if f["category"] in ("Cross-sheet mismatch", "Referential mismatch")]
    if cross:
        text += "\nCROSS-SHEET FINDINGS (add referential/consistency rules for these):\n" + "\n".join(
            f"- [{f['severity'].upper()}] {f['sheet']}.{f['column']}: {f['issue']} ({f['count']})" for f in cross[:15]
        )
    return text


def sheet_prompt_block(s: dict[str, Any]) -> str:
    lines = []
    head = f'### Sheet "{s["name"]}" — {s["rows"]:,} rows × {s["column_count"]} columns'
    if s["tab_color"]:
        head += f" [TAB COLOR: {s['tab_color']}]"
    lines.append(head)
    if s["scope_note"]:
        lines.append(f"Scope note in data: \"{s['scope_note']}\"")
    if s["mandatory_columns"]:
        lines.append("Mandatory (*) columns: " + ", ".join(s["mandatory_columns"]))
    if s["unique_key_candidates"]:
        lines.append("Unique key candidates: " + ", ".join(s["unique_key_candidates"]))
    if s["duplicate_rows"]:
        lines.append(f"Duplicate rows: {s['duplicate_rows']}")
    if s["empty_columns"]:
        lines.append("Completely empty columns: " + ", ".join(s["empty_columns"]))
    for c in s["columns"]:
        if c["type"] == "empty":
            continue
        parts = [f"- {c['name']}", c["type"], f"nulls {c['null_pct']}%",
                 f"distinct {c['distinct']}" + (" (unique)" if c["is_unique"] else "")]
        if "min_len" in c:
            parts.append(f"len {c['min_len']}" if c["min_len"] == c["max_len"] else f"len {c['min_len']}-{c['max_len']}")
        if c.get("patterns"):
            parts.append(f"pattern {c['patterns'][0]['pattern']} ({c['patterns'][0]['pct']}%)")
        if "min" in c:
            parts.append(f"range {c['min']}..{c['max']}")
        if "allowed_values" in c and not c["is_unique"]:
            vals = c["allowed_values"][:10]
            parts.append("values: " + ", ".join(vals) + (" …" if len(c["allowed_values"]) > 10 else ""))
        elif c.get("top_values"):
            parts.append("e.g. " + ", ".join(str(t["value"])[:25] for t in c["top_values"][:3]))
        if c.get("issues"):
            parts.append("ISSUES: " + "; ".join(c["issues"]))
        lines.append(" | ".join(parts))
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
