"""Normalization & data-type quality checks — finds values that must be fixed before data can be normalized.

Pure pandas/regex, no LLM. Each finding carries affected row numbers, examples and a suggested fix.
"""

from __future__ import annotations

import re
from datetime import date, datetime
from typing import Any

import numpy as np
import pandas as pd

QUALITY_ROW_LIMIT = 200_000  # rows analyzed per sheet (keeps very large files responsive)
_MAX_EXAMPLES = 5
_EXCEL_HEADER_OFFSET = 2     # DataFrame index 0 == Excel row 2 (row 1 is the header)

SEVERITY_ORDER = {"high": 0, "medium": 1, "low": 2}

_EXCEL_ERRORS = {"#n/a", "#value!", "#ref!", "#div/0!", "#num!", "#name?", "#null!", "#spill!", "#calc!", "#getting_data"}
_PLACEHOLDERS = {
    "n/a", "na", "n.a.", "null", "none", "nil", "nan", "-", "--", "---", "?", "??", ".", "tbd", "tba",
    "not available", "unknown", "missing", "blank", "empty", "0000-00-00", "00.00.0000", "00/00/0000",
}
_NUM_PLAIN = re.compile(r"^[+-]?\d+(\.\d+)?$")
_NUM_THOUSANDS = re.compile(r"^[+-]?\d{1,3}(,\d{3})+(\.\d+)?$")
_NUM_COMMA_DEC = re.compile(r"^[+-]?(\d{1,3}(\.\d{3})+|\d+),\d+$")
_NUM_SCI = re.compile(r"^[+-]?\d+(\.\d+)?[eE][+-]?\d+$")
_HIDDEN_CHARS = re.compile(r"[\x00-\x08\x0b-\x1f\x7f\u00a0\u200b-\u200d\u2060\ufeff]")
_DATE_FORMATS: list[tuple[str, re.Pattern[str], list[str]]] = [
    ("YYYY-MM-DD", re.compile(r"^\d{4}-\d{1,2}-\d{1,2}( .*)?$"), ["%Y-%m-%d"]),
    ("YYYY/MM/DD", re.compile(r"^\d{4}/\d{1,2}/\d{1,2}$"), ["%Y/%m/%d"]),
    ("DD.MM.YYYY", re.compile(r"^\d{1,2}\.\d{1,2}\.\d{4}$"), ["%d.%m.%Y"]),
    ("DD/MM/YYYY or MM/DD/YYYY", re.compile(r"^\d{1,2}/\d{1,2}/\d{4}$"), ["%d/%m/%Y", "%m/%d/%Y"]),
    ("DD-MM-YYYY", re.compile(r"^\d{1,2}-\d{1,2}-\d{4}$"), ["%d-%m-%Y"]),
    ("DD/MM/YY", re.compile(r"^\d{1,2}/\d{1,2}/\d{2}$"), ["%d/%m/%y", "%m/%d/%y"]),
]


def shape(value: str) -> str:
    """Character-class signature: digits→9, upper→A, lower→a, others kept."""
    out = []
    for ch in value[:40]:
        if ch.isdigit():
            out.append("9")
        elif ch.isalpha():
            out.append("A" if ch.isupper() else "a")
        else:
            out.append(ch)
    return "".join(out) + ("…" if len(value) > 40 else "")


def _kind(v: Any) -> str:
    if isinstance(v, (bool, np.bool_)):
        return "bool"
    if isinstance(v, (int, float, np.integer, np.floating)):
        return "number"
    if isinstance(v, (datetime, date, pd.Timestamp, np.datetime64)):
        return "date"
    return "str"


def _display(v: Any) -> str:
    if isinstance(v, float) and v.is_integer() and abs(v) < 1e15:
        return str(int(v))
    if isinstance(v, (datetime, pd.Timestamp)):
        return pd.Timestamp(v).strftime("%Y-%m-%d") if pd.Timestamp(v) == pd.Timestamp(v).normalize() else str(v)
    text = str(v)
    return text if len(text) <= 60 else text[:57] + "…"


class _Collector:
    def __init__(self, sheet: str, column: str, analyzed: int):
        self.sheet, self.column, self.analyzed = sheet, column, analyzed
        self.findings: list[dict[str, Any]] = []

    def add(self, category: str, issue: str, severity: str, values: pd.Series, fix: str) -> None:
        if values.empty:
            return
        ex = values.head(_MAX_EXAMPLES)
        self.findings.append({
            "sheet": self.sheet,
            "column": self.column,
            "category": category,
            "issue": issue,
            "severity": severity,
            "count": int(len(values)),
            "pct": round(100.0 * len(values) / self.analyzed, 2) if self.analyzed else 0.0,
            "rows": [int(i) + _EXCEL_HEADER_OFFSET for i in values.index[:50] if isinstance(i, (int, np.integer))],
            "examples": [
                {"row": int(i) + _EXCEL_HEADER_OFFSET if isinstance(i, (int, np.integer)) else None, "value": _display(v)}
                for i, v in ex.items()
            ],
            "fix": fix,
        })


def column_findings(sheet: str, column: str, raw: pd.Series) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    """Return (findings, meta) for one column. meta feeds the cross-sheet checks."""
    raw = raw.head(QUALITY_ROW_LIMIT)
    s = raw[raw.notna()]
    meta: dict[str, Any] = {"family": "empty", "max_len": 0, "code_like": False, "distinct": 0}
    col = _Collector(sheet, str(column), len(raw))

    # ── Completeness (needs the null cells too) ───────────────────────────────────
    empty_mask = raw.isna() | raw.map(lambda v: isinstance(v, str) and not v.strip())
    n_empty = int(empty_mask.sum())
    if "*" in str(column) and n_empty:
        col.add("Completeness", "Missing values in mandatory (*) column", "high",
                raw[empty_mask].map(lambda _: "(blank)"), "Fill every row — this field is mandatory for load")
    elif len(raw) >= 20 and 0.95 <= n_empty / len(raw) < 1:
        col.add("Anomaly", f"Sparse column — {n_empty / len(raw):.0%} empty, only a few rows filled", "low",
                s.head(_MAX_EXAMPLES * 10), "Confirm the field is needed; the few filled values may be stray entries")
    if s.empty:
        return col.findings, meta

    col.analyzed = len(s)
    kinds = s.map(_kind)
    strs = s[kinds == "str"].astype(str)
    stripped = strs.str.strip()
    lower = stripped.str.lower()

    # ── Invalid / placeholder content ──────────────────────────────────────
    is_err = lower.isin(_EXCEL_ERRORS)
    col.add("Invalid value", "Excel error values (#N/A, #REF!, …)", "high", strs[is_err],
            "Fix the source formula/lookup or clear the cell")
    is_blank = stripped == ""
    col.add("Null handling", "Cells containing only spaces (look empty but are not NULL)", "medium", strs[is_blank],
            "Convert to real empty/NULL")
    is_ph = lower.isin(_PLACEHOLDERS) & ~is_err
    col.add("Null handling", "Placeholder text used instead of empty (N/A, NULL, -, TBD, …)", "medium", strs[is_ph],
            "Replace placeholders with empty/NULL")

    valid = strs[~(is_err | is_blank | is_ph)]
    vstrip = valid.str.strip()

    col.add("Hidden characters", "Non-printable / non-breaking / zero-width characters", "medium",
            valid[valid.str.contains(_HIDDEN_CHARS)], "Remove hidden characters (CLEAN / regex replace)")
    ws_mask = (valid != vstrip) | vstrip.str.contains(r"\S\s{2,}\S", regex=True)
    col.add("Whitespace", "Leading/trailing or repeated inner spaces", "low", valid[ws_mask],
            "TRIM values and collapse repeated spaces")

    # ── Classify string values ─────────────────────────────────────────────
    m_plain = vstrip.str.match(_NUM_PLAIN)
    m_thousands = vstrip.str.match(_NUM_THOUSANDS)
    m_comma = vstrip.str.match(_NUM_COMMA_DEC) & ~m_thousands
    m_sci = vstrip.str.match(_NUM_SCI)
    numeric_text = m_plain | m_thousands | m_comma | m_sci
    date_fmt = pd.Series("", index=vstrip.index, dtype=object)
    for label, rx, _ in _DATE_FORMATS:
        date_fmt[(date_fmt == "") & vstrip.str.match(rx) & ~numeric_text] = label
    date_text = date_fmt != ""
    text_only = ~(numeric_text | date_text)

    nums = s[kinds == "number"]
    num_values = pd.to_numeric(nums, errors="coerce") if len(nums) else pd.Series(dtype=float)
    dates = s[kinds == "date"]
    n_number = len(nums) + int(numeric_text.sum())
    n_date = len(dates) + int(date_text.sum())
    n_text = int(text_only.sum()) + int((kinds == "bool").sum())
    total = n_number + n_date + n_text
    if total == 0:
        meta["family"] = "placeholder-only"
        return col.findings, meta

    family = max((("number", n_number), ("date", n_date), ("text", n_text)), key=lambda kv: kv[1])[0]
    share = {"number": n_number, "date": n_date, "text": n_text}[family] / total
    meta["family"] = family

    # ── Data type mismatches ───────────────────────────────────────────────
    if family == "number" and share >= 0.6:
        bad = pd.concat([valid[text_only], valid[date_text], dates]).sort_index()
        col.add("Data type mismatch", f"Non-numeric values in a numeric column ({share:.0%} numeric)", "high", bad,
                "Correct or clear non-numeric values, then convert the column to a number type")
    elif family == "date" and share >= 0.6:
        bad = pd.concat([valid[text_only], valid[numeric_text], nums]).sort_index()
        serial = num_values[(num_values > 20000) & (num_values < 80000)]
        hint = " — some look like Excel serial dates" if len(serial) else ""
        col.add("Data type mismatch", f"Non-date values in a date column ({share:.0%} dates){hint}", "high", bad,
                "Correct invalid entries and convert Excel serials; store as a real date (SAP: YYYYMMDD)")
    elif family == "text" and 0 < n_date / total < 0.3:
        col.add("Data type mismatch", "Values auto-converted to dates in a text/code column", "medium",
                pd.concat([dates, valid[date_text]]).sort_index(),
                "Re-import the column as Text so codes like 1-2 or 03/04 are not turned into dates")

    # ── Number storage / format consistency ────────────────────────────────
    if family == "number":
        if len(nums) and numeric_text.any():
            text_nums = valid[numeric_text]
            minority = text_nums if len(text_nums) <= len(nums) else nums
            col.add("Inconsistent storage", "Mix of real numbers and numbers stored as text", "medium", minority,
                    "Store the whole column one way: text if codes with leading zeros, otherwise numeric")
        col.add("Number format", "Comma used as decimal separator (e.g. 1.234,56)", "medium", valid[m_comma],
                "Normalize to '.' decimal separator without thousands separators")
        col.add("Number format", "Thousands separators stored in the value (e.g. 1,234)", "low", valid[m_thousands],
                "Remove thousands separators")
    sci_float = nums[num_values.abs() >= 1e15]
    col.add("Precision loss", "Scientific notation / >15 digit numbers (Excel truncates long IDs)", "high",
            pd.concat([valid[m_sci], sci_float]).sort_index(),
            "Re-export the column as Text so all digits are preserved")

    # ── Zero padding (SAP ALPHA conversion) ────────────────────────────────
    whole = num_values[(num_values >= 0) & (num_values == np.floor(num_values))]
    digit_vals = pd.concat([
        vstrip[vstrip.str.fullmatch(r"\d+")],
        whole.map(lambda x: str(int(x))),
    ])
    padded = False
    if len(digit_vals) and digit_vals.str.match(r"^0\d").any():
        lens = digit_vals.str.len()
        target = int(lens.max())
        short = digit_vals[lens < target]
        if len(short):
            padded = True
            col.add("Zero padding", f"Inconsistent leading zeros (longest value has {target} digits)", "medium",
                    s.loc[short.index.unique()].sort_index(),
                    f"Left-pad with zeros to {target} digits (SAP ALPHA conversion) and store as text")

    # ── Date formats & validity ────────────────────────────────────────────
    if family == "date":
        fmt_counts = date_fmt[date_text].value_counts()
        groups = len(fmt_counts) + (1 if len(dates) else 0)
        if groups > 1:
            dominant = "Excel date cells" if len(dates) >= (fmt_counts.max() if len(fmt_counts) else 0) else fmt_counts.index[0]
            minority = valid[date_text & (date_fmt != dominant)] if dominant == "Excel date cells" else \
                pd.concat([dates, valid[date_text & (date_fmt != dominant)]]).sort_index()
            col.add("Date format", f"Mixed date formats (dominant: {dominant})", "medium", minority,
                    "Standardize all dates to one format: YYYY-MM-DD (SAP DATS: YYYYMMDD)")
        invalid_idx = []
        for label, _, fmts in _DATE_FORMATS:
            subset = vstrip[date_fmt == label]
            if subset.empty:
                continue
            ok = pd.Series(False, index=subset.index)
            for f in fmts:
                ok |= pd.to_datetime(subset.str.split(" ").str[0], format=f, errors="coerce").notna()
            invalid_idx.extend(subset.index[~ok])
        col.add("Invalid value", "Impossible calendar dates (e.g. 31.02.2024, month 13)", "high",
                valid.loc[invalid_idx].sort_index(), "Correct the date; it cannot be converted as-is")

    # ── Spelling / case variants of the same value ─────────────────────────
    reported: set[Any] = set()
    txt = vstrip[text_only]
    if len(txt):
        norm = txt.str.casefold().str.replace(r"\s+", " ", regex=True)
        counts = pd.DataFrame({"norm": norm, "raw": txt}).value_counts().reset_index(name="n")
        canonical = counts.drop_duplicates("norm").set_index("norm")["raw"]  # most frequent spelling
        n_variants = counts.groupby("norm").size()
        multi = n_variants[n_variants > 1].index
        if len(multi):
            in_multi = norm.isin(multi)
            off = txt[in_multi][txt[in_multi] != norm[in_multi].map(canonical)]
            reported.update(off.index)
            col.add("Inconsistent values", f"Same value written with different case/spacing ({len(multi)} groups)",
                    "medium", valid.loc[off.index].sort_index(),
                    "Standardize to one spelling — SAP keys and codes are upper-case")

    # ── Format / length pattern deviations for code-like columns ───────────
    code_vals = vstrip[(text_only | numeric_text) & ~vstrip.str.contains(" ")]
    if len(code_vals) >= 5 and len(code_vals) / total >= 0.9 and vstrip.str.len().max() <= 40:
        shapes = code_vals.map(shape)
        top = shapes.value_counts()
        meta["code_like"] = True
        if len(top) > 1 and top.iloc[0] / len(shapes) >= 0.9 and not padded:
            dev = shapes[(shapes != top.index[0]) & ~shapes.index.isin(list(reported))]
            col.add("Format mismatch", f"Values not matching the dominant format {top.index[0]}", "medium",
                    valid.loc[dev.index],
                    f"Align to format {top.index[0]} (9=digit, A=upper, a=lower) or confirm they are valid")

    # ── Anomalies ────────────────────────────────────────────────────────────────
    display_vals = s.map(_display).str.strip()
    distinct = int(display_vals.nunique())
    meta["distinct"] = distinct
    meta["non_null"] = len(s)
    _anomalies(col, s, display_vals, family, num_values, valid, vstrip, m_plain, m_thousands, dates, date_text,
               distinct, code_like=meta["code_like"], reported=reported)

    lens = pd.concat([vstrip, nums.map(_display)]).str.len()
    meta["max_len"] = int(lens.max()) if len(lens) else 0
    return col.findings, meta


def _anomalies(
    col: _Collector, s: pd.Series, display_vals: pd.Series, family: str, num_values: pd.Series,
    valid: pd.Series, vstrip: pd.Series, m_plain: pd.Series, m_thousands: pd.Series,
    dates: pd.Series, date_text: pd.Series, distinct: int, code_like: bool, reported: set[Any],
) -> None:
    """Statistical anomalies: outliers, unexpected signs, odd dates, rare values, duplicates in keys."""
    n = len(s)

    # Duplicate keys: a column that is almost unique is very likely an identifier
    if code_like and n >= 20 and 0.97 <= distinct / n < 1:
        dup = display_vals[display_vals.duplicated(keep=False)]
        col.add("Anomaly", f"Duplicate values in a near-unique (key-like) column — {distinct:,} distinct of {n:,}",
                "high", s.loc[dup.index], "Make the key unique: merge or correct duplicate records")

    if family == "number":
        parsed = pd.concat([
            num_values,
            pd.to_numeric(vstrip[m_plain | m_thousands].str.replace(",", "", regex=False), errors="coerce"),
        ]).dropna()
        is_identifier = distinct / n >= 0.97 and bool((parsed == np.floor(parsed)).all()) if len(parsed) else True
        if len(parsed) >= 20 and not is_identifier and not code_like:
            q1, q3 = parsed.quantile(0.25), parsed.quantile(0.75)
            iqr = q3 - q1
            if iqr > 0:
                lo, hi = q1 - 3 * iqr, q3 + 3 * iqr
                out = parsed[(parsed < lo) | (parsed > hi)]
                col.add("Anomaly", f"Statistical outliers outside {_fmt_num(lo)} … {_fmt_num(hi)} (3×IQR)", "medium",
                        s.loc[out.index].sort_index(), "Verify extreme values — possible typo, unit or decimal error")
            neg = parsed[parsed < 0]
            if 0 < len(neg) <= 0.05 * len(parsed):
                col.add("Anomaly", "Unexpected negative values in a mostly positive column", "medium",
                        s.loc[neg.index].sort_index(), "Confirm sign — negatives are rare in this column")

    if family == "date":
        all_dates = pd.concat([
            pd.to_datetime(dates.map(lambda d: pd.Timestamp(d)), errors="coerce"),
            pd.to_datetime(valid[date_text].str.strip().str.split(" ").str[0], errors="coerce", format="mixed", dayfirst=True),
        ]).dropna()
        if len(all_dates):
            sentinel = all_dates.dt.year >= 9999  # SAP open-ended validity (31.12.9999) is legitimate
            future = all_dates[(all_dates > pd.Timestamp.now() + pd.Timedelta(days=366)) & ~sentinel]
            col.add("Anomaly", "Dates more than a year in the future", "medium", s.loc[future.index].sort_index(),
                    "Check for typos in the year (e.g. 2205 instead of 2025)")
            ancient = all_dates[all_dates.dt.year < 1900]
            col.add("Anomaly", "Dates before 1900", "medium", s.loc[ancient.index].sort_index(),
                    "Check for default/placeholder dates or typos in the year")

    if family == "text" and n >= 20:
        lengths = vstrip.str.len()
        if len(lengths) >= 20:
            q1, q3 = lengths.quantile(0.25), lengths.quantile(0.75)
            hi = q3 + 3 * max(q3 - q1, 1)
            long_vals = lengths[lengths > max(hi, 2 * lengths.median())]
            col.add("Anomaly", f"Unusually long values (> {int(hi)} chars) — possible merged/misplaced data", "low",
                    valid.loc[long_vals.index].sort_index(), "Check whether text from another field was pasted here")

    # Rare categories in a low-cardinality column — typically typos of a frequent value
    if n >= 50 and 2 < distinct <= 30:
        vc = display_vals.value_counts()
        rare = vc[(vc == 1) & (vc.max() >= 10)]
        if 0 < len(rare) <= max(3, distinct // 3):
            rare_rows = display_vals[display_vals.isin(rare.index) & ~display_vals.index.isin(list(reported))]
            col.add("Anomaly", f"Rare values in a code list ({len(rare_rows)} value(s) used only once among {distinct} codes)",
                    "low", s.loc[rare_rows.index].sort_index(),
                    "Verify these codes exist in SAP customizing; they may be typos")

    if n >= 10 and distinct == 1:
        col.add("Anomaly", "Constant column — the same value in every filled row", "low", s.head(1),
                "Confirm this is intended (could be a default/copied value)")


def _fmt_num(x: float) -> str:
    return f"{x:,.2f}".rstrip("0").rstrip(".")


def row_findings(sheet: str, df: pd.DataFrame) -> list[dict[str, Any]]:
    """Row-level checks: exact duplicates and rows that are mostly empty compared with the rest."""
    df = df.head(QUALITY_ROW_LIMIT)
    col = _Collector(sheet, "(entire row)", len(df))
    first = lambda v: _display(v) if pd.notna(v) else "(blank)"  # noqa: E731
    dup = df[df.duplicated(keep="first")]
    col.add("Duplicates", "Fully duplicated rows", "medium", dup.iloc[:, 0].map(first),
            "Remove duplicate rows before load")
    if len(df) >= 20 and df.shape[1] >= 5:
        filled = df.notna().sum(axis=1)
        typical = filled.median()
        sparse = filled[(filled <= 0.3 * typical) & (filled > 0)]
        if len(sparse) <= 0.1 * len(df):
            col.add("Anomaly", f"Mostly empty rows (≤ 30% of the usual {int(typical)} filled fields)", "low",
                    df.loc[sparse.index].iloc[:, 0].map(first),
                    "Check for partial/incomplete records or stray notes below the data")
    return col.findings


def _norm_name(name: Any) -> str:
    return re.sub(r"[\s*_\-.]+", "", str(name)).casefold()


def _key_values(series: pd.Series) -> pd.Series:
    return series.dropna().map(_display).str.strip()


def cross_sheet_findings(
    frames: dict[str, pd.DataFrame],
    sheet_profiles: list[dict[str, Any]],
    column_meta: dict[tuple[str, str], dict[str, Any]],
) -> list[dict[str, Any]]:
    """Same column across sheets: type/length differences and orphan values vs. a key sheet."""
    by_name: dict[str, list[tuple[str, str]]] = {}
    for sp in sheet_profiles:
        for c in sp["columns"]:
            if c["type"] != "empty":
                by_name.setdefault(_norm_name(c["name"]), []).append((sp["name"], c["name"]))

    findings: list[dict[str, Any]] = []
    for occurrences in by_name.values():
        if len({sheet for sheet, _ in occurrences}) < 2:
            continue
        label = occurrences[0][1]
        metas = {o: column_meta.get(o, {}) for o in occurrences}

        families = {o: m.get("family") for o, m in metas.items() if m.get("family") not in (None, "empty")}
        if len(set(families.values())) > 1:
            findings.append({
                "sheet": "(cross-sheet)", "column": label, "category": "Cross-sheet mismatch",
                "issue": "Same column has different data types across sheets", "severity": "high",
                "count": len(families), "pct": 0.0, "rows": [],
                "examples": [{"row": None, "value": f"{s}.{c}: {f}"} for (s, c), f in families.items()][:_MAX_EXAMPLES],
                "fix": "Use one data type for this field in every sheet",
            })
        code_lens = {o: m["max_len"] for o, m in metas.items() if m.get("code_like")}
        if len(set(code_lens.values())) > 1:
            findings.append({
                "sheet": "(cross-sheet)", "column": label, "category": "Cross-sheet mismatch",
                "issue": "Same code column has different lengths across sheets", "severity": "medium",
                "count": len(code_lens), "pct": 0.0, "rows": [],
                "examples": [{"row": None, "value": f"{s}.{c}: max {n} chars"} for (s, c), n in code_lens.items()][:_MAX_EXAMPLES],
                "fix": "Pad/format the field identically in all sheets (e.g. SAP ALPHA conversion)",
            })

        # Master = the near-unique occurrence with the most distinct values; others must reference it
        key_occ = [o for o in occurrences
                   if metas[o].get("non_null") and metas[o].get("distinct", 0) / metas[o]["non_null"] >= 0.95]
        if not key_occ:
            continue
        key_sheet, key_col = max(key_occ, key=lambda o: metas[o].get("distinct", 0))
        key_vals = set(_key_values(frames[key_sheet][key_col]))
        key_unpadded = {v.lstrip("0") for v in key_vals}
        for sheet, column in occurrences:
            if sheet == key_sheet:
                continue
            vals = _key_values(frames[sheet][column]).head(QUALITY_ROW_LIMIT)
            orphan = vals[~vals.isin(key_vals)]
            if orphan.empty:
                continue
            pad_only = orphan.map(lambda v: v.lstrip("0") in key_unpadded)
            coll = _Collector(sheet, str(column), len(vals))
            coll.add("Referential mismatch",
                     f"Values match {key_sheet}.{key_col} only after removing leading zeros (padding differs)",
                     "medium", orphan[pad_only],
                     f"Pad values to the same length as {key_sheet}.{key_col}")
            coll.add("Referential mismatch", f"Values not found in key column {key_sheet}.{key_col} (orphans)",
                     "high", orphan[~pad_only],
                     f"Create the missing {key_col} records in {key_sheet} or correct these references")
            findings.extend(coll.findings)
    return findings


def summarize(findings: list[dict[str, Any]]) -> dict[str, Any]:
    by_sev = {s: sum(1 for f in findings if f["severity"] == s) for s in SEVERITY_ORDER}
    by_cat: dict[str, int] = {}
    for f in findings:
        by_cat[f["category"]] = by_cat.get(f["category"], 0) + 1
    return {
        "findings": len(findings),
        "affected_values": sum(f["count"] for f in findings if f["sheet"] != "(cross-sheet)"),
        "columns_affected": len({(f["sheet"], f["column"]) for f in findings}),
        "by_severity": by_sev,
        "by_category": dict(sorted(by_cat.items(), key=lambda kv: -kv[1])),
        "row_limit": QUALITY_ROW_LIMIT,
    }
