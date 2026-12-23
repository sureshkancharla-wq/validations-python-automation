"""Normalization & data-type quality checks — finds values that must be fixed before data can be normalized.

Pure pandas/regex, no LLM. Each finding carries affected row numbers, examples and a suggested fix.
"""

from __future__ import annotations

import re
from difflib import SequenceMatcher, get_close_matches
from datetime import date, datetime
from typing import Any, Callable

import numpy as np
import pandas as pd

from app.services import sap_fields

QUALITY_ROW_LIMIT = 1_048_576  # rows analyzed per sheet: everything an Excel sheet can hold
_MAX_EXAMPLES = 5
_FUZZY_NAMES = 20_000       # distinct names compared for fuzzy duplicates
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
_INNER_SPACES = re.compile(r"\S\s{2,}\S")
_DIGITS = re.compile(r"^\d+\Z")
_HIDDEN_CHARS = re.compile(r"[\x00-\x08\x0b-\x1f\x7f\u00a0\u200b-\u200d\u2060\ufeff]")
_TEXT_DAMAGE: list[tuple[str, str, str, re.Pattern[str], str]] = [   # category, issue, severity, pattern, fix
    ("Encoding", "Damaged characters (e.g. Ã¼, â€“): the text was read with the wrong encoding", "high",
     re.compile("\u00c3[\u0080-\u00bf]|\u00e2\u20ac|\u00c2[\u00a0-\u00bf]|\ufffd|\u00ef\u00bf\u00bd|\u00ef\u00bb\u00bf"),
     "Export the source again as UTF-8, or repair the affected letters"),
    ("Markup in text", "HTML or XML codes inside the value (e.g. &amp;, <br>)", "medium",
     re.compile(r"&(?:amp|lt|gt|quot|nbsp|apos|#\d+);|</?(?:br|p|b|i|div|span|td|tr|li|ul)\b[^>]*>", re.I),
     "Decode the HTML codes to plain text"),
    ("Line breaks", "Line breaks or tabs inside a cell", "medium", re.compile(r"[\n\t]"),
     "Replace with a space: SAP single-line fields and load files break on them"),
    ("Special characters", "Typographic quotes, dashes, fractions or full-width characters", "low",
     re.compile("[\u2018\u2019\u201c\u201d\u2013\u2014\u2026\u00bc-\u00be\uff01-\uff5e\ufb00-\ufb06]"),
     "Replace with the plain keyboard character so searches and duplicate checks match"),
    ("Invalid value", "Test, dummy or filler text (TEST, DUMMY, XXXX, DO NOT USE, …)", "medium",
     re.compile(r"^(?:test\d*|testing|dummy\w*|sample\d*|x{3,}|asdf\w*|qwerty|abc123|do not use|deleted?|to be deleted"
                r"|temp\d*|([1-9a-z])\1{3,})$", re.I),
     "Exclude these records or replace the value before migration"),
    ("Special characters", "Value wrapped in quotes or starting with an apostrophe", "low",
     re.compile(r"""^(?:"[^"]*"|'[^']*'|'\d.*)$"""), "Remove the quotes; they become part of the value in SAP"),
]
_CODE_LIST = re.compile(r"^(?=[^,]*\d)[\w./-]{4,}(?:\s*,\s*(?=[^,]*\d)[\w./-]{4,})+$")   # 141479,151808
_SEPARATED = re.compile(r"^[^\s;|]*\w[^\s;|]*(?:\s*[;|]\s*[^\s;|]*\w[^\s;|]*)+$")        # A1;B2 but not free text with ;
_NUMBER_UNIT = re.compile(
    r"^[+-]?\d+(?:[.,]\d+)?\s?(?:kg|g|mg|lbs?|oz|mm|cm|m|km|in|inch|ft|l|ml|pcs|ea|%|usd|eur)$", re.I)
_LOOSE_PUNCTUATION = re.compile(r"(?<!\d)[\W_]+|[\W_]+(?!\d)")    # keeps 1.5 and 15 apart
_LOWER = re.compile(r"[a-z]")
_CODE = re.compile(r"^(?=.*\d)\S+$")
_WORDS = re.compile(r"^[A-Za-z][A-Za-z ]{4,}$")
_LOOKALIKE = str.maketrans("OIL", "011")
_DATE_FORMATS: list[tuple[str, re.Pattern[str], list[str]]] = [
    ("YYYY-MM-DD", re.compile(r"^\d{4}-\d{1,2}-\d{1,2}( .*)?$"), ["%Y-%m-%d"]),
    ("YYYY/MM/DD", re.compile(r"^\d{4}/\d{1,2}/\d{1,2}$"), ["%Y/%m/%d"]),
    ("DD.MM.YYYY", re.compile(r"^\d{1,2}\.\d{1,2}\.\d{4}$"), ["%d.%m.%Y"]),
    ("DD/MM/YYYY or MM/DD/YYYY", re.compile(r"^\d{1,2}/\d{1,2}/\d{4}$"), ["%d/%m/%Y", "%m/%d/%Y"]),
    ("DD-MM-YYYY", re.compile(r"^\d{1,2}-\d{1,2}-\d{4}$"), ["%d-%m-%Y"]),
    ("DD/MM/YY", re.compile(r"^\d{1,2}/\d{1,2}/\d{2}$"), ["%d/%m/%y", "%m/%d/%y"]),
]

_SAP_TABLE_PRIMARY_KEYS = {
    "MARA": ("MATNR",),
    "MARC": ("MATNR", "WERKS"),
    "MARD": ("MATNR", "WERKS", "LGORT"),
    "MARM": ("MATNR", "MEINH"),
    "MAKT": ("MATNR", "SPRAS"),
    "MVKE": ("MATNR", "VKORG", "VTWEG"),
    "MBEW": ("MATNR", "BWKEY", "BWTAR"),
    "MLAN": ("MATNR", "ALAND"),
    "KNA1": ("KUNNR",),
    "KNB1": ("KUNNR", "BUKRS"),
    "KNVV": ("KUNNR", "VKORG", "VTWEG", "SPART"),
    "KNBK": ("KUNNR", "BANKS", "BANKL", "BANKN"),
    "LFA1": ("LIFNR",),
    "LFB1": ("LIFNR", "BUKRS"),
    "LFM1": ("LIFNR", "EKORG"),
    "LFBK": ("LIFNR", "BANKS", "BANKL", "BANKN"),
    "BUT000": ("PARTNER",),
    "BUT020": ("PARTNER", "ADDRNUMBER"),
    "BUT100": ("PARTNER", "RLTYP"),
    "EQUI": ("EQUNR",),
    "IFLOT": ("TPLNR",),
    "CSKS": ("KOKRS", "KOSTL"),
    "CSKT": ("KOKRS", "KOSTL", "DATBI", "SPRAS"),
    "CEPC": ("KOKRS", "PRCTR", "DATBI"),
    "CEPCT": ("KOKRS", "PRCTR", "DATBI", "SPRAS"),
    "SKA1": ("KTOPL", "SAKNR"),
    "SKB1": ("BUKRS", "SAKNR"),
    "ANLA": ("BUKRS", "ANLN1", "ANLN2"),
    "CRHD": ("OBJTY", "OBJID"),
    "MAST": ("MATNR", "WERKS", "STLAN", "STLAL"),
    "STPO": ("STLNR", "STLKN", "STPOZ"),
    "PLKO": ("PLNTY", "PLNNR", "PLNAL"),
    "PLPO": ("PLNTY", "PLNNR", "PLNAL", "PLNFL", "PLSNO", "VORNR"),
    "MCHA": ("MATNR", "WERKS", "CHARG"),
    "KLAH": ("CLINT",),
    "KSML": ("CLFID", "CLFMT"),
    "AUSP": ("OBJEK", "ATINN", "ATZHL", "MAFID", "KLART"),
    "EINA": ("INFNR",),
    "EINE": ("INFNR", "EKORG", "ESOKZ", "WERKS"),
    "EKKO": ("EBELN",),
    "EKPO": ("EBELN", "EBELP"),
    "VBAK": ("VBELN",),
    "VBAP": ("VBELN", "POSNR"),
    "LIKP": ("VBELN",),
    "LIPS": ("VBELN", "POSNR"),
    "T001": ("BUKRS",),
    "T001W": ("WERKS",),
    "T001L": ("WERKS", "LGORT"),
    "BKPF": ("BUKRS", "BELNR", "GJAHR"),
    "BSEG": ("BUKRS", "BELNR", "GJAHR", "BUZEI"),
}
_SAP_OBJECT_KEY_FIELDS = (
    "MATNR", "KUNNR", "LIFNR", "VBELN", "EBELN", "BELNR", "AUFNR", "ANLN1",
    "EQUNR", "PERNR", "PRUEFLOS", "INFNR", "MBLNR",
)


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


def map_text(s: pd.Series, fn: Callable[[str], Any]) -> pd.Series:
    """Apply fn once per distinct text — master data repeats the same codes thousands of times."""
    codes, texts = pd.factorize(s)
    results = np.empty(len(texts), dtype=object)
    results[:] = [fn(v) for v in texts.tolist()]   # a plain list: stepping through the Index is much slower
    return pd.Series(results[codes], index=s.index, dtype=object)


def _matches(s: pd.Series, rx: re.Pattern[str]) -> pd.Series:
    """Rows whose text contains a match (anchor the pattern to test the whole text)."""
    return map_text(s, lambda v: rx.search(v) is not None).astype(bool)


def _matcher(s: pd.Series) -> Callable[[re.Pattern[str]], pd.Series]:
    """Like _matches for many patterns on the same values: the distinct texts are found only once."""
    codes, texts = pd.factorize(s)
    items = texts.tolist()
    return lambda rx: pd.Series(
        np.fromiter(map(bool, map(rx.search, items)), dtype=bool, count=len(items))[codes], index=s.index)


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
    match = _matcher(vstrip)

    col.add("Hidden characters", "Non-printable / non-breaking / zero-width characters", "medium",
            valid[_matches(valid, _HIDDEN_CHARS)], "Remove hidden characters (CLEAN / regex replace)")
    ws_mask = (valid != vstrip) | match(_INNER_SPACES)
    col.add("Whitespace", "Leading/trailing or repeated inner spaces", "low", valid[ws_mask],
            "TRIM values and collapse repeated spaces")

    for category, issue, severity, rx, fix in _TEXT_DAMAGE:
        col.add(category, issue, severity, valid[match(rx)], fix)

    # ── Classify string values ─────────────────────────────────────────────
    m_plain = match(_NUM_PLAIN)
    m_thousands = match(_NUM_THOUSANDS)
    m_list = match(_CODE_LIST) & ~m_thousands
    m_comma = match(_NUM_COMMA_DEC) & ~m_thousands & ~m_list
    m_sci = match(_NUM_SCI)
    numeric_text = m_plain | m_thousands | m_comma | m_sci
    date_fmt = pd.Series("", index=vstrip.index, dtype=object)
    for label, rx, _ in _DATE_FORMATS:
        date_fmt[(date_fmt == "") & match(rx) & ~numeric_text] = label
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

    # ── One fact per cell (first normal form) ──────────────────────────────
    col.add("Normalization", "Several values in one cell", "medium", valid[m_list | match(_SEPARATED)],
            "Split into one value per row or into separate fields (first normal form)")
    with_unit = text_only & match(_NUMBER_UNIT)
    if family == "number" or with_unit.sum() >= 0.5 * total:
        col.add("Normalization", "Number and unit in the same cell (e.g. 12 KG)", "medium", valid[with_unit],
                "Store the number and the unit in separate fields")
    _sap_field_findings(col, sap_fields.lookup(str(column)), valid, vstrip, nums)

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
        vstrip[match(_DIGITS)],
        whole.map(lambda x: str(int(x))),
    ])
    padded = False
    digit_lens = digit_vals.str.len() if len(digit_vals) else pd.Series(dtype=float)
    # Numbers of many different lengths are not padded codes, even if a few start with 0
    if len(digit_vals) >= 0.5 * total and digit_vals.str.match(r"^0\d").any() \
            and (digit_lens == digit_lens.max()).mean() >= 0.5:
        lens = digit_lens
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

        reported |= _similar_text(col, vstrip, txt, reported)

    # ── Format / length pattern deviations for code-like columns ───────────
    code_vals = vstrip[(text_only | numeric_text) & ~vstrip.str.contains(" ")]
    if len(code_vals) >= 5 and len(code_vals) / total >= 0.9 and vstrip.str.len().max() <= 40:
        shapes = map_text(code_vals, shape)
        top = shapes.value_counts()
        meta["code_like"] = True
        # In a short code list (units, types) every shape can be valid; odd codes are found as rare values
        code_list = len(code_vals) >= 50 and code_vals.nunique() <= 40 and code_vals.str.len().max() <= 4
        if len(top) > 1 and top.iloc[0] / len(shapes) >= 0.9 and not padded and not code_list:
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
               distinct, code_like=meta["code_like"], reported=reported, rows=len(raw))

    lens = pd.concat([vstrip, nums.map(_display)]).str.len()
    meta["max_len"] = int(lens.max()) if len(lens) else 0
    return col.findings, meta


def _anomalies(
    col: _Collector, s: pd.Series, display_vals: pd.Series, family: str, num_values: pd.Series,
    valid: pd.Series, vstrip: pd.Series, m_plain: pd.Series, m_thousands: pd.Series,
    dates: pd.Series, date_text: pd.Series, distinct: int, code_like: bool, reported: set[Any], rows: int,
) -> None:
    """Statistical anomalies: outliers, unexpected signs, odd dates and rare values."""
    n = len(s)

    if family == "number":
        parsed = pd.concat([
            num_values,
            pd.to_numeric(vstrip[m_plain | m_thousands].str.replace(",", "", regex=False), errors="coerce"),
        ]).dropna()
        is_identifier = distinct / n >= 0.97 and bool((parsed == np.floor(parsed)).all()) if len(parsed) else True
        if len(parsed) >= 20 and not is_identifier and not code_like:
            measured = parsed[parsed > 0]
            # Weights, prices and sizes span many magnitudes: compare magnitudes, and leave zeros to their own check
            skewed = parsed.min() >= 0 and len(measured) >= 20 and measured.quantile(0.95) > 10 * measured.median()
            basis = np.log10(measured) if skewed else parsed
            q1, q3 = basis.quantile(0.25), basis.quantile(0.75)
            iqr = q3 - q1
            if iqr > 0:
                lo, hi = q1 - 3 * iqr, q3 + 3 * iqr
                out = basis[(basis < lo) | (basis > hi)]
                if skewed:
                    lo, hi = 10 ** lo, 10 ** hi
                method = "3×IQR of the magnitude" if skewed else "3×IQR"
                col.add("Anomaly", f"Statistical outliers outside {_fmt_num(lo)} … {_fmt_num(hi)} ({method})", "medium",
                        s.loc[out.index].sort_index(), "Verify extreme values — possible typo, unit or decimal error")
            neg = parsed[parsed < 0]
            if 0 < len(neg) <= 0.05 * len(parsed):
                col.add("Anomaly", "Unexpected negative values in a mostly positive column", "medium",
                        s.loc[neg.index].sort_index(), "Confirm sign — negatives are rare in this column")
            zero = parsed[parsed == 0]
            if len(zero) and parsed.min() >= 0 and bool((parsed != np.floor(parsed)).any()):
                col.add("Anomaly", "Zero in a column of measures — probably “not maintained” rather than a real 0", "low",
                        s.loc[zero.index].sort_index(), "Clear zeros that only mean the value is missing")
            filler = [x for x in parsed.unique() if re.fullmatch(r"9{3,}", f"{x:.10g}")]
            nines = parsed[parsed.isin(filler)]
            if len(nines) > 1:
                col.add("Anomaly", "Filler numbers (999, 9999, …)", "low", s.loc[nines.index].sort_index(),
                        "Check whether these stand for “unknown” or “unlimited”")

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
            days = all_dates.dt.normalize()
            per_day = days.value_counts()
            if len(days) >= 50 and len(per_day) > 5 and per_day.iloc[0] >= 0.3 * len(days):
                same = days[days == per_day.index[0]]
                col.add("Anomaly", f"One date ({per_day.index[0]:%Y-%m-%d}) fills {len(same) / len(days):.0%} of the rows",
                        "low", s.loc[same.index].sort_index(), "Probably a migration or default date, not the real one")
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

    if n >= 10 and distinct == 1 and n > 0.05 * rows:     # sparse columns are already reported
        col.add("Anomaly", "Constant column — the same value in every filled row", "low", s.head(1),
                "Confirm this is intended (could be a default/copied value)")


def _sap_field_findings(col: _Collector, field: sap_fields.SapField | None, valid: pd.Series, vstrip: pd.Series,
                        nums: pd.Series) -> None:
    """Values the SAP field behind this column cannot hold."""
    if field is None:
        return
    if field.length:
        shown = pd.concat([vstrip, nums.map(_display)]).astype(object)
        too_long = shown[map_text(shown, len) > field.length]
        col.add("SAP field limit", f"Longer than the SAP field allows ({field.table}, {field.length} characters)", "high",
                too_long.sort_index(), f"Shorten to {field.length} characters; SAP would reject or cut the value")
        if field.kind == "FLAG":
            col.add("SAP field limit", f"SAP flag with a value other than X ({field.label})", "medium",
                    shown[shown != "X"].sort_index(), "Use X for yes and an empty cell for no")
    if field.kind == "CODE":
        col.add("SAP field limit", f"Lower-case letters in an SAP code ({field.label})", "medium",
                valid[_matches(vstrip, _LOWER)], "Convert to upper case; SAP keys are stored in upper case")
    elif field.kind == "QUAN" and len(nums):
        values = pd.to_numeric(nums, errors="coerce").astype(float)
        col.add("SAP field limit", "More than 3 decimal places in an SAP quantity", "low",
                nums[(values * 1000 - (values * 1000).round()).abs() > 1e-4], "Round to 3 decimals; SAP does so on load")


def _similar_text(col: _Collector, vstrip: pd.Series, txt: pd.Series, reported: set[Any]) -> set[Any]:
    """Near-identical spellings: punctuation, look-alike characters and rare misspellings. Returns the rows reported."""
    found: set[Any] = set()

    def variants(values: pd.Series, key: Callable[[str], str], category: str, issue: str, fix: str) -> None:
        groups: dict[str, list[str]] = {}
        for text in values.value_counts().index:              # most frequent spelling first
            if k := key(text):
                groups.setdefault(k, []).append(text)
        other = {t: same[0] for same in groups.values() for t in same[1:] if t.casefold() != same[0].casefold()}
        rows = values[values.isin(list(other))]
        rows = rows[~rows.index.isin(list(reported | found))]
        if len(rows):
            found.update(rows.index)
            col.add(category, f"{issue} ({len(other)} spellings)", "low",
                    rows.map(lambda t: f"{t} ~ {other[t]}").sort_index(), fix)

    long_enough = map_text(vstrip, lambda t: len(t) >= 4).astype(bool)
    codes = vstrip[long_enough & _matches(vstrip, _CODE)]
    variants(codes, lambda t: t.upper().translate(_LOOKALIKE), "Look-alike codes",
             "Codes that differ only by O/0 or I/L/1", "Check for a letter typed instead of a digit")
    comparable = vstrip.index.isin(txt.index) | _matches(vstrip, _DIGITS)
    variants(vstrip[long_enough & comparable], lambda t: _LOOSE_PUNCTUATION.sub("", t.casefold()), "Inconsistent values",
             "Same value apart from punctuation or spaces", "Agree on one spelling; these easily become duplicates")

    words = vstrip[_matches(vstrip, _WORDS)]
    counts = words.value_counts()
    if len(vstrip) >= 50 and 2 <= len(counts) <= 300:
        typos: dict[str, str] = {}
        for text, n in counts.items():
            near = get_close_matches(text, [t for t, m in counts.items() if m >= 20 * n], n=1, cutoff=0.85)
            if near:
                typos[text] = near[0]
        rows = words[words.isin(list(typos))]
        rows = rows[~rows.index.isin(list(reported | found))]
        if len(rows):
            found.update(rows.index)
            col.add("Possible typo", f"Rare spelling close to a frequent value ({len(typos)} value(s))", "medium",
                    rows.map(lambda t: f"{t} → {typos[t]}?").sort_index(), "Correct the spelling if it is the same value")
    return found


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


def primary_key_columns(
    sheet: str, df: pd.DataFrame, code_like_fields: set[str],
) -> tuple[list[str], str, list[str]]:
    """Return detected key columns, detection source, and missing SAP key fields."""
    field_map = {
        re.sub(r"[^A-Z0-9]", "", str(column).upper()): str(column)
        for column in df.columns
    }
    table_names = re.findall(r"[A-Z0-9]+", sheet.upper())
    table_name = next((name for name in table_names if name in _SAP_TABLE_PRIMARY_KEYS), "")
    expected = _SAP_TABLE_PRIMARY_KEYS.get(table_name)
    if not expected:
        schema_matches = []
        for candidate_table, candidate_key in _SAP_TABLE_PRIMARY_KEYS.items():
            if len(candidate_key) < 3:
                continue
            present = tuple(field for field in candidate_key if field in field_map)
            if len(present) >= 3:
                schema_matches.append((len(present), candidate_table, candidate_key))
        if schema_matches:
            best_match_count = max(match[0] for match in schema_matches)
            best_matches = [match for match in schema_matches if match[0] == best_match_count]
            if len(best_matches) == 1:
                _, table_name, expected = best_matches[0]
    if expected:
        key_fields = (("MANDT",) if "MANDT" in field_map else ()) + expected
        missing = [field for field in key_fields if field not in field_map]
        present = [field_map[field] for field in key_fields if field in field_map]
        return (present if not missing else [], "SAP table definition", missing)

    candidates = [
        field_map[field] for field in _SAP_OBJECT_KEY_FIELDS if field in field_map
    ]
    for field in sorted(code_like_fields, key=str.casefold):
        actual_name = field_map.get(re.sub(r"[^A-Z0-9]", "", field.upper()))
        if actual_name is None or actual_name in candidates:
            continue
        values = df[actual_name].dropna()
        distinct = int(values.nunique())
        if len(values) and 0.97 <= distinct / len(values) < 1:
            candidates.append(actual_name)
    return candidates, "SAP key-field heuristic" if candidates else "", []


def trimmed(df: pd.DataFrame) -> pd.DataFrame:
    """Strip text cells (blank -> NaN) so 'M-1 ' and 'M-1' are compared as the same key."""
    def clean(value: Any) -> Any:
        if not isinstance(value, str):
            return value
        value = value.strip()
        return value if value else np.nan
    return df.apply(lambda column: column.astype(object).map(clean))


def duplicate_key_findings(
    sheet: str, df: pd.DataFrame, key_columns: list[str], sap_table_key: bool = True,
) -> tuple[list[dict[str, Any]], int, list[dict[str, Any]]]:
    """Report duplicate key values and return the number of affected rows."""
    key_groups = [key_columns] if sap_table_key else [[column] for column in key_columns]
    findings: list[dict[str, Any]] = []
    affected_rows: set[int] = set()
    duplicate_keys_report: list[dict[str, Any]] = []

    for fields in key_groups:
        key_data = trimmed(df[fields])
        complete = key_data.notna().all(axis=1)
        duplicate_mask = complete & key_data.duplicated(keep=False)
        if not duplicate_mask.any():
            continue

        duplicate_keys = key_data.loc[duplicate_mask]
        duplicate_groups = int(duplicate_keys.drop_duplicates().shape[0])
        key_label = " + ".join(fields)
        grouped_rows: dict[tuple[Any, ...], list[int]] = {}
        labels = duplicate_keys.index
        groups = duplicate_keys.groupby(fields, sort=False).indices
        for key, positions in sorted(groups.items(), key=lambda kv: kv[1][0]):   # in order of first row
            key = key if isinstance(key, tuple) else (key,)
            grouped_rows[key] = [int(labels[p]) + _EXCEL_HEADER_OFFSET for p in positions]
        for key, rows in grouped_rows.items():
            key_values = [
                f"{field}={_key_display(value)}" for field, value in zip(fields, key)
            ]
            duplicate_keys_report.append({
                "fields": fields,
                "key": " | ".join(key_values) if len(fields) > 1 else key_values[0].split("=", 1)[1],
                "count": len(rows),
                "rows": rows[:50],
                "rows_truncated": len(rows) > 50,
            })

        if len(fields) == 1:
            values = duplicate_keys.iloc[:, 0].map(_display)
            prefix = "Duplicate values" if sap_table_key else "Potential duplicate values"
            issue = (
                f"{prefix} in key field {key_label}: "
                f"{int(duplicate_mask.sum()):,} rows across {duplicate_groups:,} duplicate value(s)"
            )
            fix = (
                "Correct duplicates or confirm this field is part of a composite SAP key"
                if sap_table_key else "Confirm the field's table-specific key scope before correcting duplicates"
            )
        else:
            values = _examples_only(
                duplicate_keys, lambda row: ", ".join(f"{column}={_display(row[column])}" for column in fields))
            issue = (
                f"Duplicate SAP key ({key_label}): "
                f"{int(duplicate_mask.sum()):,} rows across {duplicate_groups:,} duplicate key(s)"
            )
            fix = "Correct or remove duplicate records so the full SAP primary key is unique"

        collector = _Collector(sheet, key_label, len(key_data))
        collector.add("Duplicate key", issue, "high" if sap_table_key else "medium", values, fix)
        findings.extend(collector.findings)
        affected_rows.update(int(index) for index in duplicate_mask[duplicate_mask].index)

    return findings, len(affected_rows), duplicate_keys_report


def potential_business_duplicate_findings(
    sheet: str, df: pd.DataFrame,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Report conservative business-attribute duplicates for review, not automatic deletion."""
    field_map = {
        re.sub(r"[^A-Z0-9]", "", str(column).upper()): str(column)
        for column in df.columns
    }

    def first_field(*names: str) -> str | None:
        for name in names:
            normalized = re.sub(r"[^A-Z0-9]", "", name.upper())
            if normalized in field_map:
                return field_map[normalized]
        return None

    name = first_field("NAME1", "CUSTOMER NAME", "SUPPLIER NAME", "VENDOR NAME",
                       "BUSINESS PARTNER NAME", "DESCRIPTION", "OBJECT DESCRIPTION",
                       "KTEXT", "MAKTX", "TEXT")
    country = first_field("LAND1", "COUNTRY", "COUNTRY KEY")
    city = first_field("ORT01", "CITY")
    street = first_field("STRAS", "STREET", "STREET ADDRESS")
    postal = first_field("PSTLZ", "POSTAL CODE", "POSTCODE")
    tax = first_field("STCD1", "STCD2", "STCEG", "TAX NUMBER", "TAX ID", "VAT NUMBER")

    findings: list[dict[str, Any]] = []
    report: list[dict[str, Any]] = []
    if name:
        names_text = df[name].astype(str).str.casefold().str.replace(r"[^a-z0-9]+", "", regex=True)
        normalized_name = names_text.where(df[name].notna(), "")

        attribute_checks: list[tuple[str, list[str]]] = [
            ("name", [name]),
            ("name and country", [name, country] if country else [name]),
            ("name and city", [name, city] if city else [name]),
            ("name and postal code", [name, postal] if postal else [name]),
            ("name and street", [name, street] if street else [name]),
        ]
        for label, fields in attribute_checks:
            if not fields or any(field is None for field in fields):
                continue
            if label == "name":
                key_data = normalized_name.to_frame(name)
            else:
                key_data = pd.DataFrame({field: df[field] for field in fields})
                key_data[name] = normalized_name
            key_data = key_data[[field for field in key_data.columns if field is not None]]
            complete = pd.Series(True, index=key_data.index)
            for field in key_data.columns:
                complete &= _filled(key_data[field])
            duplicate_mask = complete & key_data.duplicated(keep=False)
            if not duplicate_mask.any():
                continue
            duplicate_data = key_data.loc[duplicate_mask]
            group_count = int(duplicate_data.drop_duplicates().shape[0])
            values = _examples_only(
                duplicate_data, lambda row: ", ".join(f"{field}={_display(row[field])}" for field in fields))
            affected_rows = [int(index) + _EXCEL_HEADER_OFFSET for index in duplicate_mask[duplicate_mask].index]
            report.append({
                "fields": fields,
                "match": label,
                "count": int(duplicate_mask.sum()),
                "groups": group_count,
                "rows": affected_rows[:50],
            })
            collector = _Collector(sheet, " + ".join(fields), len(df))
            collector.add(
                "Potential duplicate",
                f"{int(duplicate_mask.sum())} rows share the same normalized {label} "
                f"across {group_count} potential duplicate group(s); require business review",
                "medium",
                values,
                "Review and confirm whether these records represent the same business entity",
            )
            findings.extend(collector.findings)

    # Conservative fuzzy matching for text-based master-data identities.
    # Exact matches are handled above; this section only creates review findings.
    if name:
        raw_names = df[name].dropna().astype(str).str.strip()
        raw_names = raw_names[raw_names != ""]
        normalized_names = raw_names.str.casefold().str.replace(r"[^a-z0-9]+", "", regex=True)
        normalized_names = normalized_names[normalized_names != ""]

        # first raw spelling and row labels of every distinct normalized name, in order of appearance
        representative_names: dict[str, str] = {}
        name_rows: dict[str, list[Any]] = {}
        raw_kept = raw_names.loc[normalized_names.index].tolist()
        for index, normalized, raw in zip(normalized_names.index.tolist(), normalized_names.tolist(), raw_kept):
            rows = name_rows.get(normalized)
            if rows is None:
                representative_names[normalized] = raw
                rows = name_rows[normalized] = []
            rows.append(index)

        context_fields = [field for field in (country, city, postal) if field]
        context_cache: dict[str, set[tuple[str, ...]]] = {}

        def contexts(normalized: str) -> set[tuple[str, ...]]:
            """Complete (country, city, postal) values of the rows with this name, compared case-blind."""
            if normalized not in context_cache:
                found = set()
                for index in name_rows[normalized]:
                    cells = [df.at[index, field] for field in context_fields]
                    if all(pd.notna(c) for c in cells):
                        found.add(tuple(str(c).strip().casefold() for c in cells))
                context_cache[normalized] = found
            return context_cache[normalized]

        fuzzy_pairs: list[tuple[str, str, float]] = []
        # The first 500 names are compared with the first _FUZZY_NAMES names (comparing with every name of a
        # large sheet took hours). Letter counts give, for all names at once, the upper bound of the similarity
        # that SequenceMatcher.quick_ratio computes; only names that can reach 0.88 are compared in full.
        unique_normalized = list(representative_names)[:_FUZZY_NAMES]
        lengths = np.fromiter(map(len, unique_normalized), dtype=np.int64, count=len(unique_normalized))
        letter_counts = _letter_counts(unique_normalized)
        for left_position, left_normalized in enumerate(unique_normalized[:500]):
            left_name = representative_names[left_normalized]
            right = slice(left_position + 1, None)
            shared = np.minimum(letter_counts[right], letter_counts[left_position]).sum(axis=1)
            total = lengths[right] + lengths[left_position]
            possible = (np.abs(lengths[right] - lengths[left_position]) <= 6) & (2 * shared >= 0.88 * total)
            for offset in np.flatnonzero(possible):
                right_normalized = unique_normalized[left_position + 1 + int(offset)]
                score = SequenceMatcher(None, left_normalized, right_normalized, autojunk=False).ratio()
                if score >= 0.88:
                    right_name = representative_names[right_normalized]
                    if context_fields and not contexts(left_normalized) & contexts(right_normalized):
                        continue
                    fuzzy_pairs.append((left_name, right_name, score))
                    if len(fuzzy_pairs) >= 50:
                        break
            if len(fuzzy_pairs) >= 50:
                break

        if fuzzy_pairs:
            pair_values = pd.Series([
                f"{left} ~ {right} ({score:.0%})"
                for left, right, score in fuzzy_pairs
            ])
            collector = _Collector(sheet, name, len(df))
            collector.add(
                "Fuzzy duplicate",
                f"{len(fuzzy_pairs)} potential fuzzy text match(es) found in {name}",
                "medium",
                pair_values,
                "Review spelling, abbreviations, punctuation, spacing, and name ordering",
            )
            findings.extend(collector.findings)
            report.append({
                "fields": [name],
                "match": "fuzzy name",
                "count": len(fuzzy_pairs),
                "groups": len(fuzzy_pairs),
                "rows": [],
                "pairs": [
                    {"left": left, "right": right, "similarity": round(score, 4)}
                    for left, right, score in fuzzy_pairs
                ],
            })

    if tax and country:
        key_data = df[[tax, country]]
        complete = key_data.notna().all(axis=1)
        duplicate_mask = complete & key_data.duplicated(keep=False)
        if duplicate_mask.any():
            duplicate_data = key_data.loc[duplicate_mask]
            values = _examples_only(
                duplicate_data, lambda row: f"{tax}={_display(row[tax])}, {country}={_display(row[country])}")
            collector = _Collector(sheet, f"{tax} + {country}", len(df))
            collector.add(
                "Potential duplicate",
                "Repeated populated tax identity with the same country",
                "high",
                values,
                "Confirm whether the tax identity belongs to one entity or is intentionally shared",
            )
            findings.extend(collector.findings)

    return findings, report


def _key_display(value: Any) -> str:
    if isinstance(value, float) and value.is_integer() and abs(value) < 1e15:
        return str(int(value))
    if isinstance(value, (datetime, pd.Timestamp)):
        return pd.Timestamp(value).strftime("%Y-%m-%d") if pd.Timestamp(value) == pd.Timestamp(value).normalize() else str(value)
    return str(value)


def _examples_only(data: pd.DataFrame, label: Callable[[pd.Series], str]) -> pd.Series:
    """One entry per row of data, with label(row) worked out only for the rows shown as examples.
    _Collector uses the count and row numbers of every entry but the values of the first few only."""
    out = pd.Series("", index=data.index, dtype=object)
    head = data.head(_MAX_EXAMPLES)
    if len(head):
        out.iloc[:len(head)] = head.apply(label, axis=1).to_numpy()
    return out


_LETTER_INDEX = {c: i for i, c in enumerate("abcdefghijklmnopqrstuvwxyz0123456789")}


def _letter_counts(texts: list[str]) -> np.ndarray:
    """How often each of a-z and 0-9 occurs in each text (texts hold only those characters)."""
    counts = np.zeros((len(texts), len(_LETTER_INDEX)), dtype=np.uint16)
    for row, text in enumerate(texts):
        for ch in text:
            counts[row, _LETTER_INDEX[ch]] += 1
    return counts


def _filled(column: pd.Series) -> pd.Series:
    """True where the cell has a value that is not blank after stripping (as str(value).strip() != "")."""
    return column.notna() & column.astype(str).str.strip().ne("")


def _key_values(series: pd.Series) -> pd.Series:
    """Values as shown (_display), stripped. Text, nearly all of an SAP extract, is done with pandas string
    methods instead of one Python call per value; other values still go through _display."""
    values = series.dropna()
    if values.empty:
        return values.astype(object)
    is_text = np.fromiter((type(v) is str for v in values.to_numpy()), bool, len(values))
    shown = pd.Series(np.empty(len(values), dtype=object), index=values.index)
    if is_text.any():
        text = values[is_text]
        long = text.str.len() > 60
        shown[is_text] = text.where(~long, text.str.slice(0, 57) + "…")
    if not is_text.all():
        shown[~is_text] = values[~is_text].map(_display)
    return shown.str.strip()


def cross_sheet_findings(
    frames: dict[str, pd.DataFrame],
    sheet_profiles: list[dict[str, Any]],
    column_meta: dict[tuple[str, str], dict[str, Any]],
    on_progress: Any = None,
) -> list[dict[str, Any]]:
    """Same column across sheets: type/length differences and orphan values vs. a key sheet.

    on_progress(done, total, column) is called before each shared column is compared."""
    by_name: dict[str, list[tuple[str, str]]] = {}
    for sp in sheet_profiles:
        for c in sp["columns"]:
            if c["type"] != "empty":
                by_name.setdefault(_norm_name(c["name"]), []).append((sp["name"], c["name"]))

    findings: list[dict[str, Any]] = []
    shared = [o for o in by_name.values() if len({sheet for sheet, _ in o}) >= 2]
    for done, occurrences in enumerate(shared):
        label = occurrences[0][1]
        if on_progress:
            on_progress(done, len(shared), label)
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
            pad_only = orphan.str.lstrip("0").isin(key_unpadded)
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
