"""Shared building blocks for the material pre-checks and the SAP rules runner."""

from __future__ import annotations

import re
from datetime import date, datetime, time
from itertools import repeat
from typing import Any, Iterator, NamedTuple
from urllib.parse import urlencode

import numpy as np
import pandas as pd

EXCEL_ROW_OFFSET = 2          # DataFrame index 0 == Excel row 2 (row 1 is the header)
BLANK = "(blank)"
NO_TYPE = "(type unknown)"
MAX_BUCKET_RECORDS = 5_000    # rows kept per count bucket; failing checks always keep every row
MAX_BREAKDOWN = 200           # distinct values listed per count check

# Canonical SAP field -> other headers seen for it (compared without punctuation, upper-case)
FIELD_ALIASES: dict[str, tuple[str, ...]] = {
    "MATNR": ("MATERIAL", "MATERIALNUMBER", "MATERIALNO"),
    "MAKTX": ("MAKTX2", "MATERIALDESCRIPTION", "MATERIALDESCRIPTIONSHORTTEXT"),
    "MTART": ("MATERIALTYPE",),
    "MBRSH": ("INDUSTRYSECTOR",),
    "MATKL": ("MATERIALGROUP",),
    "WGBEZ": ("MATKLDESC", "WGBEZ60", "MATERIALGROUPDESCRIPTION"),
    "MEINS": ("BASEUNITOFMEASURE", "BASEUNIT", "BASEUOM"),
    "BSTME": ("PURCHASEORDERUNITOFMEASURE", "PURCHASEORDERUNIT", "ORDERUNIT"),
    "BISMT": ("OLDMATERIALNUMBER",),
    "BRGEW": ("GROSSWEIGHT",),
    "NTGEW": ("NETWEIGHT",),
    "GEWEI": ("WEIGHTUNIT",),
    "VOLUM": ("VOLUME",),
    "VOLEH": ("VOLUMEUNIT",),
    "LAENG": ("LENGTH",),
    "BREIT": ("BREITT", "WIDTH"),
    "HOEHE": ("HEIGHT",),
    "MEABM": ("UNITOFDIMENSION",),
    "PRDHA": ("PRODH", "PRODUCTHIERARCHY"),
    "MFRPN": ("MANUFACTURERPARTNUMBER",),
    "SPART": ("DIVISION",),
    "TRAGR": ("TRANSPORTATIONGROUP",),
    "LABOR": ("LABORATORYDESIGNOFFICE", "LABOFFICE"),
    "MSTAE": ("CROSSPLANTMATERIALSTATUS",),
    "MSTAV": ("VMSTA", "CROSSDISTRIBUTIONCHAINMATERIALSTATUS"),
    "MTPOSMARA": ("MTPOSMARAA", "GENERALITEMCATEGORYGROUP"),
    "REVLV": ("REVISIONLEVEL", "REVISION", "REVISIONNUMBER", "REV"),
}
OBJECT_KEYS = ("MATNR", "KUNNR", "LIFNR", "PARTNER", "EQUNR", "ANLN1", "SAKNR", "KOSTL", "PRCTR")


class Record(NamedTuple):
    """One source row that belongs to a check result."""
    check_key: str
    bucket: str
    sheet: str
    row_no: int
    object_key: str
    material_type: str
    value: str
    detail: str


def norm(name: Any) -> str:
    return re.sub(r"[^A-Z0-9]", "", str(name).upper())


def alias_names(field: str) -> set[str]:
    """Normalised headers under which a field may appear."""
    wanted = norm(field)
    names = {wanted}
    for canonical, aliases in FIELD_ALIASES.items():
        if wanted == canonical or wanted in aliases:
            names.update((canonical, *aliases))
    return names


def same_field(left: str, right: str) -> bool:
    """True when two field lists such as "MATNR + MAKTX" and "MAKTX2" name a common SAP field."""
    names = [{alias for part in re.split(r"[+,;/|&]", text) if norm(part) for alias in alias_names(part)}
             for text in (left, right)]
    return bool(names[0] & names[1])


def rule_ref(project_id: str, result: dict[str, Any]) -> str:
    """Link into the SAP Rules tab: the rule itself, or for a pre-check the saved rules on the same field."""
    if result["source"] == "rule":
        query = {"project": project_id, "domain": result["group"], "rule": result["key"].removeprefix("rule:")}
    else:
        query = {"project": project_id, "domain": "material_master", "field": result["field"],
                 "check": result["id"], "name": result["name"]}
    return "/sap-rules?" + urlencode(query)


def field_ref(project_id: str, domain: str, field: str) -> str:
    """Link into the SAP Rules tab showing the saved rules on one field."""
    return "/sap-rules?" + urlencode({"project": project_id, "domain": domain or "material_master", "field": field})


def to_text(value: Any) -> str:
    """Trimmed text of a cell; blanks become '' and 123.0 becomes '123'."""
    if isinstance(value, str):
        return value.strip()
    if value is None or value is pd.NaT:
        return ""
    if isinstance(value, float):
        if value != value:  # NaN
            return ""
        # 15 significant digits is what Excel shows; hides binary noise such as 0.30000000000000004
        return str(int(value)) if value.is_integer() else format(value, ".15g")
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d") if value.time() == time() else value.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(value, date):
        return value.isoformat()
    return str(value).strip()


def by_unique(values: pd.Series, fn) -> pd.Series:
    """Apply fn once per distinct value — much faster on repetitive master data."""
    mapping = {v: fn(v) for v in values.unique()}
    return values.map(mapping)


def _match_sheet(name: str, sheets: dict[str, Any]) -> str | None:
    wanted = norm(name)
    if not wanted:
        return None
    for sheet in sheets:
        if norm(sheet) == wanted:
            return sheet
    partial = [s for s in sheets if wanted in re.findall(r"[A-Z0-9]+", s.upper())]
    return partial[0] if len(partial) == 1 else None


class SourceWorkbook:
    """Sheets of the uploaded file with trimmed-text access and SAP-aware lookups."""

    def __init__(self, frames: dict[str, pd.DataFrame], references: dict[str, pd.DataFrame] | None = None):
        """`frames` are the file's sheets; `references` are the project's config tables (e.g. T134), which are only
        used to look values up and are never checked themselves. A file sheet wins over a config table of the same name."""
        self.frames = frames
        taken = {norm(s) for s in frames}
        self.references = {s: df for s, df in (references or {}).items() if norm(s) not in taken}
        self._sheets = {**self.references, **frames}
        self._columns = {
            sheet: {norm(c): c for c in reversed(list(df.columns))} for sheet, df in self._sheets.items()
        }
        self._text: dict[tuple[str, str], pd.Series] = {}
        self._types: dict[str, pd.Series] = {}

    # ── Lookups ────────────────────────────────────────────────────────────
    def find_sheet(self, name: str) -> str | None:
        """Exact (punctuation-insensitive) sheet name of the file, else the only sheet carrying it as a word."""
        return _match_sheet(name, self.frames)

    def find_reference(self, name: str) -> str | None:
        """A table to look values up in: a sheet of the file, else one of the project's config tables."""
        return self.find_sheet(name) or _match_sheet(name, self.references)

    def find_column(self, sheet: str, field: str) -> str | None:
        columns, wanted = self._columns[sheet], norm(field)
        if wanted in columns:
            return columns[wanted]
        for canonical, aliases in FIELD_ALIASES.items():
            if wanted == canonical or wanted in aliases:
                for name in (canonical, *aliases):
                    if name in columns:
                        return columns[name]
        return None

    def text(self, sheet: str, column: str) -> pd.Series:
        key = (sheet, column)
        if key not in self._text:
            self._text[key] = self._sheets[sheet][column].astype(object).map(to_text).astype(object)
        return self._text[key]

    def field(self, sheet: str, field: str) -> pd.Series | None:
        column = self.find_column(sheet, field)
        return None if column is None else self.text(sheet, column)

    def object_key(self, sheet: str) -> pd.Series:
        """Values identifying the record in result lists (material number where available)."""
        for field in OBJECT_KEYS:
            values = self.field(sheet, field)
            if values is not None:
                return values
        return self.text(sheet, self.frames[sheet].columns[0])

    def shared_key(self, left: str, right: str) -> str | None:
        return next((f for f in OBJECT_KEYS if self.find_column(left, f) and self.find_column(right, f)), None)

    def lookup(self, sheet: str, other: str, field: str) -> pd.Series | None:
        """Bring `field` of another sheet onto `sheet` through their shared object key.

        Keys with more than one distinct value on the other sheet are ambiguous and return blank.
        """
        key, target = self.shared_key(sheet, other), self.field(other, field)
        if key is None or target is None:
            return None
        pairs = pd.DataFrame({"k": self.field(other, key), "v": target}).drop_duplicates()
        pairs = pairs[(pairs["k"] != "") & ~pairs["k"].duplicated(keep=False)]
        return self.field(sheet, key).map(pairs.set_index("k")["v"]).fillna("").astype(object)

    # ── Material type ──────────────────────────────────────────────────────
    def material_type(self, sheet: str) -> pd.Series:
        """Material type per row, taken from the sheet itself or joined via the material number."""
        if sheet not in self._types:
            types = self.field(sheet, "MTART")
            if types is None:
                for other in self.frames:
                    if other != sheet and self.find_column(other, "MTART") and self.find_column(other, "MATNR") \
                            and self.find_column(sheet, "MATNR"):
                        types = self.lookup(sheet, other, "MTART")
                        types = types.where(types != "", NO_TYPE)
                        break
            else:
                types = types.where(types != "", BLANK)
            if types is None:
                types = pd.Series(NO_TYPE, index=self.frames[sheet].index, dtype=object)
            self._types[sheet] = types
        return self._types[sheet]


class ResultBuilder:
    """Collects check results plus every source row behind them."""

    def __init__(self, workbook: SourceWorkbook):
        self.wb = workbook
        self.results: list[dict[str, Any]] = []
        self._batches: list[tuple[str, str, str, pd.Index, pd.Series, pd.Series | str]] = []
        self.groups: list[dict[str, Any]] = []

    def _base(self, key: str, check_id: str, name: str, field: str, sheet: str, severity: str,
              source: str, group: str) -> dict[str, Any]:
        return {
            "key": key, "id": check_id, "name": name, "field": field, "sheet": sheet, "severity": severity,
            "source": source, "group": group, "kind": "check", "status": "passed", "reason": "", "fix": "", "detail": "",
            "total": 0, "unique": 0, "error_count": 0, "by_type": [],
        }

    def _by_type(self, sheet: str, bad: pd.Series) -> list[dict[str, Any]]:
        types = self.wb.material_type(sheet)
        totals, errors = types.value_counts(), types[bad].value_counts()
        return [{"type": t, "total": int(n), "errors": int(errors.get(t, 0))} for t, n in totals.items()]

    def _add_records(self, key: str, bucket: str, sheet: str, mask: pd.Series,
                     values: pd.Series, detail: pd.Series | str) -> None:
        idx = mask.index[mask]
        if bucket:
            idx = idx[:MAX_BUCKET_RECORDS]
        self._batches.append((key, bucket, sheet, idx, values, detail))

    @property
    def records(self) -> Iterator[Record]:
        """Rows behind all results, built one by one: large files yield millions of them."""
        for key, bucket, sheet, idx, values, detail in self._batches:
            objects, types = self.wb.object_key(sheet).loc[idx], self.wb.material_type(sheet).loc[idx]
            details = repeat(detail) if isinstance(detail, str) else detail.loc[idx]
            for i, o, t, v, d in zip(idx, objects, types, values.loc[idx], details):
                yield Record(key, bucket, sheet, int(i) + EXCEL_ROW_OFFSET, o, t, v, d)

    def check(self, check_id: str, name: str, field: str, sheet: str, bad: pd.Series, values: pd.Series, *,
              severity: str = "medium", detail: pd.Series | str = "", fix: str = "",
              source: str = "precheck", group: str = "", key: str = "", **extra: Any) -> dict[str, Any]:
        """Add a pass/fail check. `bad` marks the violating rows of `sheet`."""
        bad = bad.fillna(False).astype(bool)
        result = self._base(key or check_id, check_id, name, field, sheet, severity, source, group)
        errors = int(bad.sum())
        result.update(
            status="failed" if errors else "passed", total=len(bad), error_count=errors, fix=fix,
            unique=int(values[values != ""].nunique()), by_type=self._by_type(sheet, bad), **extra,
        )
        if isinstance(detail, str):  # a text shared by all rows is kept once, not on every record
            result["detail"], detail = detail, ""
        self.results.append(result)
        if errors:
            self._add_records(result["key"], "", sheet, bad, values, detail)
        return result

    def not_run(self, check_id: str, name: str, field: str, reason: str, *, sheet: str = "",
                severity: str = "medium", source: str = "precheck", group: str = "", key: str = "",
                **extra: Any) -> None:
        result = self._base(key or check_id, check_id, name, field, sheet, severity, source, group)
        result.update(status="not_run", reason=reason, **extra)
        self.results.append(result)

    def counts(self, check_id: str, name: str, field: str, sheet: str, labels: pd.Series, values: pd.Series, *,
               group: str = "", link: str = "blank", duplicates: pd.Series | None = None,
               list_values: bool = True) -> None:
        """Add a count per label and material type.

        link="blank" keeps the rows of the blank bucket for drill-down; link="all" keeps every bucket.
        """
        types = self.wb.material_type(sheet)
        result = self._base(check_id, check_id, name, field, sheet, "low", "precheck", group)
        sizes = labels.value_counts()
        per_type: dict[str, dict[str, int]] = {}
        for (label, mtype), n in pd.DataFrame({"l": labels, "t": types}).value_counts().items():
            per_type.setdefault(label, {})[mtype] = int(n)
        shown = list(sizes.items()) if list_values else [(BLANK, sizes[BLANK])] if BLANK in sizes else []
        breakdown = []
        for label, n in shown[:MAX_BREAKDOWN]:
            entry: dict[str, Any] = {
                "value": label, "count": int(n), "by_type": per_type[label],
                "linked": link == "all" or label == BLANK,
            }
            if duplicates is not None:
                entry["duplicates"] = int((duplicates & (labels == label)).sum())
            breakdown.append(entry)
        # The blank bucket must stay visible even when it is not among the most frequent values
        if len(shown) > MAX_BREAKDOWN and BLANK in sizes and all(b["value"] != BLANK for b in breakdown):
            breakdown.append({"value": BLANK, "count": int(sizes[BLANK]), "by_type": per_type[BLANK], "linked": True})
        blank = values == ""
        result.update(
            kind="count", status="info", total=len(values), unique=int(values[~blank].nunique()),
            blank_count=int(blank.sum()), breakdown=breakdown, breakdown_truncated=len(shown) > MAX_BREAKDOWN,
            by_type=self._by_type(sheet, blank),
        )
        self.results.append(result)
        for entry in breakdown:
            if entry["linked"]:
                self._add_records(check_id, entry["value"], sheet, labels == entry["value"], values, "")


def summarize(results: list[dict[str, Any]]) -> dict[str, Any]:
    status = {s: sum(r["status"] == s for r in results) for s in ("failed", "passed", "not_run", "info")}
    return {
        **status,
        "checks": len(results),
        "errors": sum(r["error_count"] for r in results),
        "precheck_failed": sum(r["status"] == "failed" and r["source"] == "precheck" for r in results),
        "rules_failed": sum(r["status"] == "failed" and r["source"] == "rule" for r in results),
        "rules_total": sum(r["source"] == "rule" for r in results),
    }


# ── Field count summary ────────────────────────────────────────────────────
_ZERO_TEXT = re.compile(r"[+-]?0+(?:[.,]0*)?|[+-]?[.,]0+")


def canonical_field(field: str) -> str:
    """One name per SAP field, so "Material Type" and "MTART" land in the same group."""
    wanted = norm(field)
    for canonical, aliases in FIELD_ALIASES.items():
        if wanted == canonical or wanted in aliases:
            return canonical
    return wanted


def count_column(values: pd.Series) -> dict[str, int]:
    """Rows, filled values and distinct filled values of one column; nulls, blanks and zero-only values do not count."""
    rows = len(values)
    present = values.dropna()
    if pd.api.types.is_bool_dtype(present.dtype):
        filled = present
        zero = 0
    elif pd.api.types.is_numeric_dtype(present.dtype):
        is_zero = present == 0
        filled, zero = present[~is_zero], int(is_zero.sum())
    else:
        # work on each distinct value once and count how often it occurs: much faster than a per-row map
        codes, uniques = pd.factorize(present, sort=False)
        kinds = np.zeros(len(uniques), dtype=np.int8)       # 0 blank, 1 zero, 2 filled
        filled_texts = set()
        zero_match = _ZERO_TEXT.fullmatch
        for i, value in enumerate(uniques):
            text = value.strip() if isinstance(value, str) else to_text(value)
            if not text:
                continue
            if text[0] in "+-.,0" and zero_match(text):
                kinds[i] = 1
            else:
                kinds[i] = 2
                filled_texts.add(text)
        counts = np.bincount(codes, minlength=len(uniques))
        filled_n, zero = int(counts[kinds == 2].sum()), int(counts[kinds == 1].sum())
        return {"rows": rows, "filled": filled_n, "zero": zero, "blank": rows - filled_n - zero,
                "distinct": len(filled_texts)}
    return {"rows": rows, "filled": len(filled), "zero": zero, "blank": rows - len(filled) - zero,
            "distinct": int(filled.nunique())}


def field_summary(fields: list[dict[str, Any]], results: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Add the checks that looked at each field (same sheet, or checks without a sheet) and their errors."""
    for item in fields:
        mine = [r for r in results if r.get("field") and same_field(item["field"], r["field"])
                and r.get("sheet") in ("", None, item["sheet"])]
        failed = [r for r in mine if r["status"] == "failed"]
        item.update(checks=len(mine), failed=len(failed), errors=sum(r["error_count"] for r in failed),
                    rules=sum(r["source"] == "rule" for r in mine))
    return fields
