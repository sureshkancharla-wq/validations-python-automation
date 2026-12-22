"""Material Master (MARA) pre-checks agreed with the business — deterministic, no AI."""

from __future__ import annotations

import re
from decimal import Decimal, InvalidOperation
from typing import Iterable

import numpy as np
import pandas as pd

from app.services.precheck_core import BLANK, EXCEL_ROW_OFFSET, ResultBuilder, SourceWorkbook, by_unique

MAX_DECIMALS = 3
MAX_DESCRIPTION = 40

_NOT_APPLICABLE = {"#N/A", "N/A", "NA", "N.A.", "NOT APPLICABLE"}
_DO_NOT_USE = re.compile(r"\bdo\s*not\s*use\b|\bdon'?t\s+use\b|\bDNU\b", re.I)
_UNASSIGNED = re.compile(r"\bun[\s-]?assigned\b|\bnot\s+assigned\b", re.I)
_BROKEN_ENCODING = re.compile("\ufffd|\u00c3[\u0080-\u00bf\u0192]|\u00c2[\u0080-\u00bf]|\u00e2\u20ac|\u00ef\u00bb\u00bf")

# Fields compared inside every duplicate-material group
_CONFLICT_FIELDS = [
    ("MAKTX", "description"), ("REVLV", "revision"), ("MTART", "material type"),
    ("MEINS", "base unit of measure"), ("MATKL", "material group"), ("PRDHA", "product hierarchy"),
]
_UNIT_COUNTS = [  # (id, field, label, group)
    ("CNT_MBRSH", "MBRSH", "Industry sector", "Classification"),
    ("CNT_MEINS", "MEINS", "Base unit of measure", "Units of measure"),
    ("CNT_BSTME", "BSTME", "Purchase order unit of measure", "Units of measure"),
    ("CNT_GEWEI", "GEWEI", "Weight unit", "Weight, volume and dimensions"),
    ("CNT_VOLEH", "VOLEH", "Volume unit", "Weight, volume and dimensions"),
    ("CNT_MEABM", "MEABM", "Dimension unit", "Weight, volume and dimensions"),
]
_STATUS_COUNTS = [
    ("CNT_SPART", "SPART", "Division", "Status and organisation"),
    ("CNT_TRAGR", "TRAGR", "Transportation group", "Status and organisation"),
    ("CNT_LABOR", "LABOR", "Laboratory / design office", "Status and organisation"),
    ("CNT_MSTAE", "MSTAE", "Cross-plant material status", "Status and organisation"),
    ("CNT_MSTAV", "MSTAV", "Cross-distribution-chain status", "Status and organisation"),
    ("CNT_MTPOS", "MTPOS_MARA", "General item category group", "Status and organisation"),
]
_QUANTITIES = [
    ("BRGEW", "Gross weight"), ("NTGEW", "Net weight"), ("VOLUM", "Volume"),
    ("LAENG", "Length"), ("BREIT", "Width"), ("HOEHE", "Height"),
]


def pattern_of(value: str) -> str:
    """Business pattern of a code: which character kinds it is made of."""
    digit = any(c.isdigit() for c in value)
    alpha = any(c.isalpha() for c in value)
    base = "Alphanumeric" if digit and alpha else "Numeric" if digit else "Alphabetic" if alpha else "Symbols only"
    extras = [name for name, present in (
        ("hyphen", "-" in value),
        ("space", " " in value),
        ("special character", any(not c.isalnum() and c not in "- " for c in value)),
    ) if present]
    return " + ".join([base, *extras])


def parse_number(value: str) -> Decimal | None:
    """Plain or thousands-separated number; None when it cannot be read unambiguously."""
    if re.fullmatch(r"[+-]?\d{1,3}(,\d{3})+(\.\d+)?", value):
        value = value.replace(",", "")
    try:
        number = Decimal(value)
    except InvalidOperation:
        return None
    return number if number.is_finite() else None


def _decimals(value: str) -> int:
    number = parse_number(value)
    return 0 if number is None else max(0, -number.normalize().as_tuple().exponent)


def find_base_sheet(wb: SourceWorkbook) -> str | None:
    """The general-data sheet: named MARA, else the first with material number and type."""
    candidates = [s for s in wb.frames if wb.find_column(s, "MATNR") and len(wb.frames[s])]
    named = wb.find_sheet("MARA")
    if named in candidates:
        return named
    return next((s for s in candidates if wb.find_column(s, "MTART")), None)


class _MaterialChecks:
    def __init__(self, wb: SourceWorkbook, out: ResultBuilder, base: str):
        self.wb, self.out, self.base = wb, out, base

    def locate(self, field: str) -> str | None:
        """Sheet holding a field: the base sheet, else another sheet keyed by material number."""
        if self.wb.find_column(self.base, field):
            return self.base
        return next((s for s in self.wb.frames
                     if len(self.wb.frames[s]) and self.wb.find_column(s, "MATNR") and self.wb.find_column(s, field)),
                    None)

    def on_base(self, field: str) -> pd.Series | None:
        """Field aligned to the base sheet, joined from another sheet when needed."""
        sheet = self.locate(field)
        if sheet is None or sheet == self.base:
            return None if sheet is None else self.wb.field(sheet, field)
        return self.wb.lookup(self.base, sheet, field)

    def value_lists(self, checks: list[tuple[str, str, str, str]]) -> None:
        for check_id, field, label, group in checks:
            self.value_counts(check_id, field, label, group)

    def unit_counts(self) -> None:
        self.value_lists(_UNIT_COUNTS)

    def status_counts(self) -> None:
        self.value_lists(_STATUS_COUNTS)

    def other_fields(self) -> None:
        self.filled_only("CNT_PRDHA", "PRDHA", "Product hierarchy — total, unique and blank", "Status and organisation")
        self.filled_only("CNT_BISMT", "BISMT", "Old material number — filled or blank", "Material number")
        self.filled_only("CNT_MFRPN", "MFRPN", "Manufacturer part number — filled or blank", "Material number")

    # ── Material number ────────────────────────────────────────────────────
    def material_number(self) -> None:
        g, sheet = "Material number", self.base
        column = self.wb.find_column(sheet, "MATNR")
        values, raw = self.wb.text(sheet, column), self.wb.frames[sheet][column]
        self._content("MAT_C", "Material number", "MATNR", sheet, values, g)
        self.out.check("MAT_C004", "Material number contains special characters", "MATNR", sheet,
                       by_unique(values, lambda v: bool(re.search(r"[^A-Za-z0-9\- ]", v))), values, group=g,
                       fix="Confirm the character is allowed; letters, digits, hyphen and space are not reported")
        spaced = raw.map(lambda v: isinstance(v, str) and v != v.strip() and bool(v.strip()))
        shown = raw.map(lambda v: f'"{v}"' if isinstance(v, str) else "").astype(object)
        self.out.check("MAT_C005", "Material number has leading or trailing spaces", "MATNR", sheet, spaced, shown,
                       group=g, fix="Trim the value. All other checks already compare trimmed values")
        labels = by_unique(values, lambda v: pattern_of(v) if v else BLANK)
        repeated = values.duplicated(keep=False) & (values != "")
        self.out.counts("MAT_P001", "Material number patterns", "MATNR", sheet, labels, values, group=g,
                        link="all", duplicates=repeated)

    def _content(self, prefix: str, label: str, field: str, sheet: str, values: pd.Series, group: str) -> None:
        upper = values.str.upper()
        self.out.check(f"{prefix}001", f"{label} is blank", field, sheet, values == "", values,
                       severity="high", group=group, fix="Provide a value")
        self.out.check(f"{prefix}002", f'{label} contains the word "NULL"', field, sheet, upper == "NULL", values,
                       severity="high", group=group, fix="Replace the text with a real value")
        self.out.check(f"{prefix}003", f"{label} is not applicable (#N/A, N/A)", field, sheet,
                       upper.isin(_NOT_APPLICABLE), values, severity="high", group=group,
                       fix="Usually a failed lookup in the source file; correct the value")

    # ── Duplicates ─────────────────────────────────────────────────────────
    def duplicates(self) -> None:
        g, sheet = "Duplicates", self.base
        material = self.wb.field(sheet, "MATNR")
        fields = {f: self.on_base(f) for f, _ in _CONFLICT_FIELDS}
        combos = [
            ("MAT_D001", "Duplicate material number", []),
            ("MAT_D002", "Duplicate material + description", ["MAKTX"]),
            ("MAT_D003", "Duplicate material + description + material type", ["MAKTX", "MTART"]),
            ("MAT_D004", "Duplicate material + description + material type + unit of measure",
             ["MAKTX", "MTART", "MEINS"]),
        ]
        for check_id, name, extra in combos:
            missing = [f for f in extra if fields[f] is None]
            label = " + ".join(["MATNR", *extra])
            if missing:
                self._missing(check_id, name, label, missing, g, "high")
                continue
            key = material
            for f in extra:
                key = key + " | " + fields[f]
            dup = (material != "") & key.duplicated(keep=False)
            self._duplicate_check(check_id, name, label, key, dup, fields, "high",
                                  "Keep one record per material number")

        # "123-A" and "123-B" share the base number 123: may be valid variants, so for review only
        base_no = by_unique(material, lambda v: v.split("-", 1)[0].strip())
        info = pd.DataFrame({"b": base_no, "m": material, "h": material.str.contains("-", regex=False)})
        info = info[(info["b"] != "") & (info["m"] != "")]
        stats = info.groupby("b").agg(materials=("m", "nunique"), hyphen=("h", "any"))
        shared = set(stats.index[(stats["materials"] > 1) & stats["hyphen"]])
        self._duplicate_check(
            "MAT_D005", "Same material number before the first hyphen", "MATNR", base_no, base_no.isin(shared),
            fields, "low", "Review: these can be valid variants or the same part created twice", values=material)

        repeated = (material != "") & material.duplicated(keep=False)
        for n, (field, label) in enumerate(_CONFLICT_FIELDS, start=11):
            check_id, name = f"MAT_D0{n}", f"Duplicate material with different {label}"
            values = fields[field]
            if values is None:
                self._missing(check_id, name, field, [field], g, "high")
                continue
            differs = values.groupby(material).transform("nunique") > 1
            self.out.check(check_id, name, field, sheet, repeated & differs, values, severity="high", group=g,
                           detail=f"Same material number carries more than one {label}",
                           fix=f"Decide which {label} is correct for this material")

    def _duplicate_check(self, check_id: str, name: str, label: str, key: pd.Series, dup: pd.Series,
                         fields: dict[str, pd.Series | None], severity: str, fix: str,
                         values: pd.Series | None = None) -> None:
        rows = dup.index[dup]
        codes, keys = pd.factorize(key[dup])
        order = np.argsort(codes, kind="stable")
        members = np.split(rows.to_numpy()[order] + EXCEL_ROW_OFFSET, np.cumsum(np.bincount(codes))[:-1]) if len(rows) else []

        # Distinct values are only spelled out for the groups that really differ
        differing: dict[str, dict[int, str]] = {}
        for f, column in fields.items():
            if column is None:
                continue
            pairs = pd.DataFrame({"g": codes, "v": column[dup].to_numpy()}).drop_duplicates()
            pairs = pairs[pairs["g"].duplicated(keep=False)]
            differing[f] = {g: "Different: " + ", ".join(v or BLANK for v in vs[:5]) + (" …" if len(vs) > 5 else "")
                            for g, vs in pairs.groupby("g", sort=False)["v"].agg(list).items()}
        texts = []
        for g, (group_key, numbers) in enumerate(zip(keys, members)):
            compared = {f: "Not in file" if f not in differing else differing[f].get(g, "Same")
                        for f, _ in _CONFLICT_FIELDS}
            self.out.groups.append({"check_id": check_id, "check": name, "key": group_key, "count": len(numbers),
                                    "rows": numbers[:50].tolist(), "rows_truncated": len(numbers) > 50,
                                    "compared": compared})
            different = [f for f in differing if g in differing[f]]
            texts.append(f"{len(numbers)} rows share {group_key}"
                         + (f"; differs in {', '.join(different)}" if different else "; no differences"))
        details = pd.Series("", index=key.index, dtype=object)
        if texts:
            details.loc[rows] = np.array(texts, dtype=object)[codes]
        self.out.check(check_id, name, label, self.base, dup, key if values is None else values, severity=severity,
                       group="Duplicates", detail=details, fix=fix, group_count=len(keys))

    # ── Description ────────────────────────────────────────────────────────
    def description(self) -> None:
        g, sheet = "Description", self.locate("MAKTX")
        if sheet is None:
            self._missing("DES_C001", "Material description checks", "MAKTX", ["MAKTX"], g, "high")
            return
        values, material = self.wb.field(sheet, "MAKTX"), self.wb.field(sheet, "MATNR")
        self._content("DES_C", "Description", "MAKTX", sheet, values, g)
        self.out.check("DES_C004", f"Description longer than {MAX_DESCRIPTION} characters", "MAKTX", sheet,
                       values.str.len() > MAX_DESCRIPTION, values, severity="high", group=g,
                       detail=values.str.len().map(lambda n: f"{n} characters").astype(object),
                       fix=f"SAP stores {MAX_DESCRIPTION} characters; shorten the text")
        self.out.check("DES_C005", "Description contains non-ASCII characters (load file must be UTF-8)", "MAKTX",
                       sheet, by_unique(values, lambda v: not v.isascii()), values, severity="low", group=g,
                       fix="Keep the file in UTF-8 when extracting and loading")
        self.out.check("DES_C006", "Description has broken encoding or control characters", "MAKTX", sheet,
                       by_unique(values, lambda v: bool(_BROKEN_ENCODING.search(v))
                                 or any(ord(c) < 32 or ord(c) == 127 for c in v)),
                       values, severity="high", group=g, fix="Extract the data again as UTF-8")
        self.out.check("DES_C007", 'Description says "do not use"', "MAKTX", sheet,
                       by_unique(values, lambda v: bool(_DO_NOT_USE.search(v))), values, group=g,
                       fix="Confirm whether this material should be migrated")
        filled = (values != "") & (material != "")
        materials_per_text = material.where(filled).groupby(values).transform("nunique")
        self.out.check("DES_D001", "Same description used by different materials", "MAKTX", sheet,
                       filled & (materials_per_text > 1), values, group=g,
                       detail=materials_per_text.fillna(0).map(lambda n: f"{int(n)} materials share this text").astype(object),
                       fix="Check whether these are the same part under different numbers")

    # ── Material type, industry sector, material group ─────────────────────
    def classification(self) -> None:
        g = "Classification"
        if (found := self._need("MTART", "TYP_C001", "Material type checks", g, "high")):
            sheet, values = found
            self.out.check("TYP_C001", "Material type is not 4 characters", "MTART", sheet,
                           values.str.len() != 4, values, severity="high", group=g, fix="Use the 4-character SAP type")
            self.config("TYP_R001", "Material type exists in config table T134", "MTART", sheet, values, "T134", g)
            self.out.counts("CNT_MTART", "Material type — count per value", "MTART", sheet,
                            values.where(values != "", BLANK), values, group=g)
        if (found := self._need("MBRSH", "IND_C001", "Industry sector is not M", g, "low")):
            sheet, values = found
            self.out.check("IND_C001", "Industry sector is not M (manufacturing)", "MBRSH", sheet, values != "M",
                           values, severity="low", group=g, fix="Ask the business whether these can be converted to M")
        if (found := self._need("MATKL", "GRP_C001", "Material group checks", g)):
            sheet, values = found
            self.out.check("GRP_C001", "Material group is blank", "MATKL", sheet, values == "", values, group=g,
                           fix="Assign a material group")
            text = self.wb.field(sheet, "WGBEZ")
            shown = values if text is None else values + " " + text
            for check_id, name, rx in (("GRP_C002", "unassigned", _UNASSIGNED), ("GRP_C003", "do not use", _DO_NOT_USE)):
                self.out.check(check_id, f'Material group is marked "{name}"', "MATKL", sheet,
                               by_unique(shown, lambda v, rx=rx: bool(rx.search(v))), shown, group=g,
                               fix="Assign a valid material group")
            self.config("GRP_R001", "Material group exists in config table T023", "MATKL", sheet, values, "T023", g)
            self.out.counts("GRP_P001", "Material group patterns", "MATKL", sheet,
                            by_unique(values, lambda v: pattern_of(v) if v else BLANK), values, group=g, link="all")

    # ── Units of measure ───────────────────────────────────────────────────
    def units(self) -> None:
        g = "Units of measure"
        if (found := self._need("MEINS", "UOM_C001", "Base unit of measure checks", g, "high")):
            sheet, values = found
            self.out.check("UOM_C001", "Base unit of measure is blank", "MEINS", sheet, values == "", values,
                           severity="high", group=g, fix="Provide the base unit")
            self.iso_unit(sheet, values, g)
        name = "Purchase order unit equals base unit"
        if (found := self._need("BSTME", "UOM_C002", name, g)):
            sheet, values = found
            base_unit = self.wb.field(sheet, "MEINS")
            if base_unit is None:
                base_unit = self.wb.lookup(sheet, self.base, "MEINS")
            if base_unit is None:
                self._missing("UOM_C002", name, "BSTME", ["MEINS"], g)
            else:
                self.out.check("UOM_C002", name, "BSTME", sheet, (values != "") & (values == base_unit), values,
                               severity="low", group=g, fix="Clear BSTME; it is only needed when it differs from MEINS")

    def iso_unit(self, sheet: str, values: pd.Series, group: str) -> None:
        name = "Base unit has an ISO code in config table T006"
        ref = self.wb.find_reference("T006")
        unit, iso = (self.wb.field(ref, "MSEHI"), self.wb.field(ref, "ISOCODE")) if ref else (None, None)
        if iso is None:
            reason = "Sheet T006 has no ISOCODE column" if ref else "Add a sheet named T006 (MSEHI, ISOCODE) to the file or upload T006 under Config tables"
            self.out.not_run("UOM_R001", name, "MEINS", reason, sheet=sheet, severity="high", group=group)
            return
        valid = set(iso) - {""}
        if unit is not None:
            valid |= set(unit[iso != ""])
        self.out.check("UOM_R001", name, "MEINS", sheet, (values != "") & ~values.isin(valid), values,
                       severity="high", group=group, fix="Map the unit to one with an ISO code in the target system")

    def config(self, check_id: str, name: str, field: str, sheet: str, values: pd.Series, table: str, group: str) -> None:
        ref = self.wb.find_reference(table)
        allowed = self.wb.field(ref, field) if ref else None
        if allowed is None:
            reason = f"Sheet {table} has no {field} column" if ref else f"Add a sheet named {table} with column {field} to the file or upload {table} under Config tables"
            self.out.not_run(check_id, name, field, reason, sheet=sheet, severity="high", group=group)
            return
        self.out.check(check_id, name, field, sheet, (values != "") & ~values.isin(set(allowed)), values,
                       severity="high", group=group, fix=f"Correct the value or configure it in {table}")

    # ── Weights, volume, dimensions ────────────────────────────────────────
    def quantities(self) -> None:
        g = "Weight, volume and dimensions"
        for field, label in _QUANTITIES:
            sheet = self.locate(field)
            if sheet is None:
                self._missing(f"QTY_{field}_1", f"{label} checks", field, [field], g)
                continue
            values = self.wb.field(sheet, field)
            self.out.check(f"QTY_{field}_1", f"{label} is not a valid number", field, sheet,
                           by_unique(values, lambda v: bool(v) and parse_number(v) is None), values, severity="high",
                           group=g, fix="Correct the number format")
            self.out.check(f"QTY_{field}_2", f"{label} has more than {MAX_DECIMALS} decimals", field, sheet,
                           by_unique(values, lambda v: _decimals(v) > MAX_DECIMALS), values, group=g,
                           fix=f"Round to {MAX_DECIMALS} decimals")
            self.filled_only(f"CNT_{field}", field, f"{label} — filled, zero or blank", g, zero=True)
        name = "Net weight is greater than gross weight"
        sheet = self.locate("BRGEW")
        if sheet is None or not self.wb.find_column(sheet, "NTGEW"):
            self._missing("QTY_W001", name, "NTGEW", ["BRGEW", "NTGEW on the same sheet"], g, "high")
            return
        gross, net = self.wb.field(sheet, "BRGEW"), self.wb.field(sheet, "NTGEW")
        numbers = [by_unique(s, parse_number).map(lambda d: float(d) if d is not None else float("nan")).astype(float)
                   for s in (gross, net)]
        self.out.check("QTY_W001", name, "NTGEW", sheet, numbers[1] > numbers[0], net, severity="high", group=g,
                       detail=("Net " + net + " > gross " + gross).astype(object), fix="Correct the net or gross weight")

    # ── Counts ─────────────────────────────────────────────────────────────
    def value_counts(self, check_id: str, field: str, label: str, group: str) -> None:
        if (found := self._need(field, check_id, f"{label} — count per value", group, "low")):
            sheet, values = found
            self.out.counts(check_id, f"{label} — count per value", field, sheet,
                            values.where(values != "", BLANK), values, group=group)

    def filled_only(self, check_id: str, field: str, name: str, group: str, zero: bool = False) -> None:
        if (found := self._need(field, check_id, name, group, "low")):
            sheet, values = found
            labels = by_unique(values, lambda v: BLANK if not v else "(zero)" if zero and parse_number(v) == 0 else "(filled)")
            self.out.counts(check_id, name, field, sheet, labels, values, group=group)

    # ── Helpers ────────────────────────────────────────────────────────────
    def _need(self, field: str, check_id: str, name: str, group: str,
              severity: str = "medium") -> tuple[str, pd.Series] | None:
        sheet = self.locate(field)
        if sheet is None:
            self._missing(check_id, name, field, [field], group, severity)
            return None
        return sheet, self.wb.field(sheet, field)

    def _missing(self, check_id: str, name: str, field: str, missing: list[str], group: str,
                 severity: str = "medium") -> None:
        self.out.not_run(check_id, name, field, f"Column not found in the file: {', '.join(missing)}",
                         group=group, severity=severity)


# Independent sections in report order -> fields they read. Sections can run in separate processes.
SECTIONS: dict[str, tuple[str, ...]] = {
    "material_number": ("MATNR",),
    "duplicates": ("MATNR", *(f for f, _ in _CONFLICT_FIELDS)),
    "description": ("MATNR", "MAKTX"),
    "classification": ("MATNR", "MTART", "MBRSH", "MATKL", "WGBEZ"),
    "units": ("MATNR", "MEINS", "BSTME", "MSEHI", "ISOCODE"),
    "quantities": ("MATNR", *(f for f, _ in _QUANTITIES)),
    "unit_counts": ("MATNR", *(check[1] for check in _UNIT_COUNTS)),
    "status_counts": ("MATNR", *(check[1] for check in _STATUS_COUNTS)),
    "other_fields": ("MATNR", "PRDHA", "BISMT", "MFRPN"),
}


def run_material_prechecks(wb: SourceWorkbook, out: ResultBuilder, sections: Iterable[str] = SECTIONS) -> bool:
    """Run the given sections. Returns False when the file holds no material master data."""
    base = find_base_sheet(wb)
    if base is None:
        return False
    checks = _MaterialChecks(wb, out, base)
    for section in sections:
        getattr(checks, section)()
    return True
