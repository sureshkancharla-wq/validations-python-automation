"""Relationships between the columns of one sheet: dependencies, conditional fields, ordering and copies.

Values that break an otherwise reliable relationship are reported; the relationships themselves are kept for
the rule-generation prompt as conditions the SAP rule runner understands.
"""

from __future__ import annotations

from datetime import date, datetime
from typing import Any

import numpy as np
import pandas as pd

from app.services import sap_fields
from app.services.eda_quality import _Collector, _display

_SAMPLE = 12_000
_MIN_ROWS = 50
_RELIABLE = 0.98             # share of rows that must follow a relationship before exceptions count as errors
_MAX_PER_KIND = 12
_MAX_PER_TRIGGER = 2         # a field that "implies" many others only marks a group of records


def _ref(name: str) -> bool:
    """Column names the rule conditions can refer to."""
    return name.replace("_", "").isalnum() and not name[0].isdigit()


class _Columns:
    """Every column as integer codes (0 = blank), which makes comparing many pairs cheap."""

    def __init__(self, df: pd.DataFrame):
        self.names: list[str] = []
        self.codes: list[np.ndarray] = []
        self.texts: list[np.ndarray] = []           # text of each code; [0] is blank
        self.numbers: dict[int, np.ndarray] = {}    # value per code, for numeric and date columns
        self.dates: set[int] = set()
        self.rows = len(df)
        for name in df.columns:
            raw_codes, uniques = pd.factorize(df[name].astype(object))
            shown = [_display(v).strip() for v in uniques]
            text_codes, texts = pd.factorize(np.array(["", *shown], dtype=object))
            if len(texts) < 2:
                continue
            position = len(self.names)
            self.names.append(str(name))
            self.codes.append(text_codes[raw_codes + 1].astype(np.int32))    # raw code -1 (missing) -> blank
            self.texts.append(np.asarray(texts, dtype=object))
            kinds = {type(v) for v in uniques}
            if all(issubclass(k, (int, float, np.number)) and not issubclass(k, bool) for k in kinds):
                self.numbers[position] = pd.to_numeric(pd.Series(texts), errors="coerce").to_numpy(dtype=float)
            elif all(issubclass(k, (datetime, date)) for k in kinds):
                self.dates.add(position)
                self.numbers[position] = np.array(
                    [np.nan if pd.isna(t) else t.toordinal() for t in
                     pd.to_datetime(pd.Series(texts), errors="coerce", format="mixed")], dtype=float)

    def filled(self, i: int) -> np.ndarray:
        """Rows with a value; a zero quantity means "not maintained"."""
        filled = self.codes[i] > 0
        if i in self.numbers and i not in self.dates:
            filled = filled & (self.numbers[i][self.codes[i]] != 0)
        return filled

    def value(self, i: int, row: int) -> str:
        return self.texts[i][self.codes[i][row]] or "(blank)"


def _strongest(a: np.ndarray, b: np.ndarray, width: int) -> tuple[float, int]:
    """Share of rows whose b is the most frequent b of their a, and the number of distinct a."""
    pairs, counts = np.unique(a.astype(np.int64) * width + b, return_counts=True)
    keys, start = np.unique(pairs // width, return_index=True)
    return float(np.maximum.reduceat(counts, start).sum() / len(a)), len(keys)


def analyze(sheet: str, df: pd.DataFrame, key_columns: list[str]) -> tuple[list[dict[str, Any]], list[dict[str, str]]]:
    """Return (findings, relationships) of one sheet."""
    findings: list[dict[str, Any]] = []
    relations: list[dict[str, str]] = []
    if len(df) < _MIN_ROWS or df.shape[1] < 2:
        return findings, relations
    cols = _Columns(df)

    def add(column: str, category: str, issue: str, severity: str, rows: np.ndarray, text: Any, fix: str) -> None:
        collector = _Collector(sheet, column, cols.rows)
        values = pd.Series([text(r) for r in rows[:50]], index=df.index[rows[:50]], dtype=object)
        collector.add(category, issue, severity, values, fix)
        for finding in collector.findings:       # only the first rows are described, all are counted
            finding["count"], finding["pct"] = int(len(rows)), round(100.0 * len(rows) / cols.rows, 2)
        findings.extend(collector.findings)

    copies = _copies(cols, relations)
    _dependencies(cols, copies, add, relations)
    _conditional(cols, copies, add, relations)
    _ordering(cols, add, relations)
    _same_except_key(cols, key_columns, copies, add)
    return findings, relations


def _sample_rows(cols: _Columns) -> np.ndarray:
    return np.linspace(0, cols.rows - 1, min(cols.rows, _SAMPLE)).astype(int)


def _copies(cols: _Columns, relations: list[dict[str, str]]) -> dict[int, int]:
    """Columns that repeat another one (for example MFRPN filled with MATNR), as {copy: original}."""
    pick = _sample_rows(cols)
    sample = [t[c[pick]] for t, c in zip(cols.texts, cols.codes)]
    sample = [pd.util.hash_array(values, categorize=False) for values in sample]
    copies: dict[int, int] = {}
    for i in range(len(sample)):
        if i in copies or len(cols.texts[i]) < 21:
            continue
        for j in range(i + 1, len(sample)):
            both = (cols.codes[i][pick] > 0) & (cols.codes[j][pick] > 0)
            if both.sum() >= _MIN_ROWS and both.mean() >= 0.5 and (sample[i] == sample[j])[both].mean() >= 0.98 \
                    and np.mean(cols.codes[i][pick][both] != np.bincount(cols.codes[i][pick][both]).argmax()) > 0.5:
                copies[j] = i
                relations.append({"text": f"{cols.names[j]} repeats {cols.names[i]} in almost every row", "condition": ""})
    return copies


def _dependencies(cols: _Columns, copies: dict[int, int], add: Any, relations: list[dict[str, str]]) -> None:
    """Columns that are fixed by another column, such as a group description by its group (third normal form)."""
    pick = _sample_rows(cols)
    share = []                      # share of the most frequent value among filled rows
    for codes in cols.codes:
        filled = codes[codes > 0]
        share.append(np.bincount(filled).max() / len(filled))
    usable = [i for i in range(len(cols.names)) if i not in copies and share[i] < 0.9
              and (cols.codes[i] > 0).sum() >= _MIN_ROWS]
    seen: set[frozenset[int]] = set()
    exact: dict[int, list[int]] = {}
    listed = broken = 0
    for a in usable:
        if not 3 <= len(cols.texts[a]) - 1 <= cols.rows / 5:
            continue
        for b in usable:
            pair = frozenset((a, b))
            if a == b or pair in seen:
                continue
            width = len(cols.texts[b])
            sa, sb = cols.codes[a][pick], cols.codes[b][pick]
            both = (sa > 0) & (sb > 0)
            if both.sum() < _MIN_ROWS:
                continue
            strength, distinct = _strongest(sa[both], sb[both], width)
            if strength < _RELIABLE - 0.01 or both.sum() / distinct < 4 or strength - share[b] < 0.3:
                continue

            # Promising in the sample: verify on every row
            both = (cols.codes[a] > 0) & (cols.codes[b] > 0)
            ca, cb, rows = cols.codes[a][both], cols.codes[b][both], np.flatnonzero(both)
            pairs, counts = np.unique(ca.astype(np.int64) * width + cb, return_counts=True)
            keys = pairs // width
            order = np.lexsort((counts, keys))
            last = np.append(keys[order][1:] != keys[order][:-1], True)     # most frequent b of each a
            usual = np.zeros(len(cols.texts[a]), dtype=np.int64)
            top = np.zeros(len(usual))
            usual[keys[order][last]] = pairs[order][last] % width
            top[keys[order][last]] = counts[order][last]
            follows = cb == usual[ca]
            if follows.mean() < _RELIABLE:
                continue
            seen.add(pair)
            name_a, name_b = cols.names[a], cols.names[b]
            if follows.all():
                exact.setdefault(a, []).append(b)
            else:
                size = np.bincount(ca, minlength=len(usual))
                clear = (size >= 5) & (top >= 0.8 * np.maximum(size, 1))     # groups with an obvious usual value
                off = rows[~follows & clear[ca]]
                if len(off) and broken < _MAX_PER_KIND:
                    broken += 1
                    add(name_b, "Inconsistent lookup", f"{name_b} differs from the usual value for the same {name_a}",
                        "medium", off, lambda r: f"{cols.value(a, r)} → {cols.value(b, r)} "
                                                 f"(usually {cols.texts[b][usual[cols.codes[a][r]]]})",
                        f"Use one {name_b} for each {name_a}, or confirm the exceptions")
            if listed < 2 * _MAX_PER_KIND:
                listed += 1
                relations.append({"text": f"{name_b} is determined by {name_a}"
                                  + ("" if follows.all() else f" ({(~follows).sum():,} exceptions)"), "condition": ""})
    for a, dependents in list(exact.items())[:_MAX_PER_KIND]:
        names, one = ", ".join(cols.names[b] for b in dependents), len(dependents) == 1
        rows = np.flatnonzero(cols.codes[a] > 0)
        first = np.sort(rows[np.unique(cols.codes[a][rows], return_index=True)[1]])
        add(cols.names[a], "Normalization", f"{names} depend{'s' if one else ''} only on {cols.names[a]} "
            f"but {'is' if one else 'are'} repeated on every row", "low", first,
            lambda r: " → ".join(cols.value(i, r) for i in (a, *dependents[:3])),
            f"Keep {names} once per {cols.names[a]} in a lookup table (third normal form)")


def _conditional(cols: _Columns, copies: dict[int, int], add: Any, relations: list[dict[str, str]]) -> None:
    """Fields that are filled whenever another one is, such as a unit next to a quantity."""
    filled = np.column_stack([cols.filled(i) for i in range(len(cols.names))])
    count = filled.sum(axis=0).astype(float)
    # Counts stay exact in float32 below 2^24 rows, far more than an Excel sheet can hold
    as_number = filled.astype(np.float32)
    present = np.column_stack([codes > 0 for codes in cols.codes]).astype(np.float32)
    given = (as_number.T @ present).astype(float) / np.maximum(count, 1)[:, None]    # P(b present | a filled)
    options = []
    for b in range(len(count)):
        overall = present[:, b].mean()
        best = [(given[a, b], count[a], a) for a in range(len(count))
                if a != b and count[a] >= _MIN_ROWS and given[a, b] >= _RELIABLE and given[a, b] - overall >= 0.3
                and copies.get(b) != a and copies.get(a) != b]
        # The most widely filled trigger says the most, and a quantity more than a code
        for strength, size, a in sorted(best, key=lambda x: (x[2] in cols.numbers, x[1]), reverse=True)[:2]:
            field, trigger = sap_fields.lookup(cols.names[b]), sap_fields.lookup(cols.names[a])
            unit = bool(field and field.check_table == "T006" and trigger and trigger.kind == "QUAN")
            options.append((unit, strength, size, a, b))
    options.sort(key=lambda x: x[:3], reverse=True)       # units of a quantity first, then the most reliable
    used: dict[int, int] = {}
    kept = []
    for unit, strength, _, a, b in options:
        if unit or used.get(a, 0) < _MAX_PER_TRIGGER:
            used[a] = used.get(a, 0) + 1
            kept.append((strength, a, b))
    reported = 0
    for position, (strength, a, b) in enumerate(kept):
        name_a, name_b = cols.names[a], cols.names[b]
        measure = a in cols.numbers and a not in cols.dates
        missing = np.flatnonzero(filled[:, a] & (cols.codes[b] == 0))
        if position < 2 * _MAX_PER_KIND and _ref(name_a) and _ref(name_b):
            when = f"{name_a} <> 0" if measure else f"{name_a} IS NOT NULL"
            relations.append({"text": f"{name_b} is filled when {name_a} is"
                              + (f" ({len(missing):,} exceptions)" if len(missing) else ""),
                              "condition": f"IF {when} THEN {name_b} IS NOT NULL"})
        if len(missing) and reported < _MAX_PER_KIND:
            reported += 1
            add(name_b, "Conditional completeness", f"{name_b} is blank although {name_a} is filled "
                f"({strength:.1%} of such rows have both)", "medium", missing,
                lambda r: f"{name_a}={cols.value(a, r)}, {name_b}=(blank)",
                f"Fill {name_b} wherever {name_a} is maintained")


def _ordering(cols: _Columns, add: Any, relations: list[dict[str, str]]) -> None:
    """Related measures or dates where one is practically never above the other (net/gross, created/changed)."""
    items = list(cols.numbers)
    listed = 0
    for x, a in enumerate(items):
        va = cols.numbers[a][cols.codes[a]]
        for b in items[x + 1:]:
            if (a in cols.dates) != (b in cols.dates):
                continue
            vb = cols.numbers[b][cols.codes[b]]
            with np.errstate(invalid="ignore"):
                both = np.isfinite(va) & np.isfinite(vb)
                if a not in cols.dates:
                    both &= (va > 0) & (vb > 0)
                if both.sum() < _MIN_ROWS:
                    continue
                if a not in cols.dates and not 0.1 <= (va == vb)[both].mean() < 1:
                    continue            # unrelated measures are ordered only by chance
                above, below = both & (va > vb), both & (va < vb)
            for low, high, wrong, right in ((a, b, above, below), (b, a, below, above)):
                if wrong.sum() > (1 - _RELIABLE) * both.sum() or wrong.sum() >= 0.25 * right.sum():
                    continue
                name_low, name_high, rows = cols.names[low], cols.names[high], np.flatnonzero(wrong)
                if _ref(name_low) and _ref(name_high) and listed < _MAX_PER_KIND:
                    listed += 1
                    relations.append({"text": f"{name_low} does not exceed {name_high}"
                                      + (f" ({len(rows):,} exceptions)" if len(rows) else ""),
                                      "condition": f"{name_low} <= {name_high}"})
                if len(rows):
                    add(f"{name_low} + {name_high}", "Cross-field conflict",
                        f"{name_low} is greater than {name_high}, unlike almost all other rows", "medium", rows,
                        lambda r: f"{name_low}={cols.value(low, r)}, {name_high}={cols.value(high, r)}",
                        "Check both values; one is probably mistyped or they are swapped")
                break


def _same_except_key(cols: _Columns, key_columns: list[str], copies: dict[int, int], add: Any) -> None:
    """Records that agree in every field except their key: likely the same object created twice."""
    keys = {i for i, name in enumerate(cols.names) if name in key_columns}
    if not keys:
        return
    skip = keys | {c for c, o in copies.items() if o in keys} | {o for c, o in copies.items() if c in keys}
    rest = [i for i in range(len(cols.names)) if i not in skip]
    if len(rest) < 4:
        return
    combined = np.zeros(cols.rows, dtype=np.uint64)
    filled = np.zeros(cols.rows, dtype=np.int32)
    with np.errstate(over="ignore"):
        for i in rest:
            combined = combined * np.uint64(1_000_003) + pd.util.hash_array(cols.codes[i].astype(np.int64) + (i << 32))
            filled += cols.codes[i] > 0
    enough = filled >= max(4, 0.5 * np.median(filled))
    keyed = np.all([cols.codes[i] > 0 for i in keys], axis=0)
    same = pd.Series(combined).duplicated(keep=False).to_numpy() & enough & keyed
    rows = np.flatnonzero(same)
    # When most records repeat, the columns simply do not identify a record
    if 1 < len(rows) <= 0.5 * cols.rows:
        order = rows[np.argsort(combined[rows], kind="stable")]     # keep matching records next to each other
        label = " + ".join(cols.names[i] for i in sorted(keys))
        add(label, "Potential duplicate", f"Records identical in all other {len(rest)} columns, only {label} differs",
            "medium", order, lambda r: " | ".join(cols.value(i, r) for i in sorted(keys)),
            "Check whether these are the same object created more than once")
