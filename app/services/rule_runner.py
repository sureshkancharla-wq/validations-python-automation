"""Runs saved SAP rules against an uploaded file by parsing their condition text — no AI, no eval().

Supported conditions (case-insensitive, combinable with AND / OR / parentheses / IF … THEN …):
    NOT NULL · FIELD IS [NOT] NULL · LENGTH <= 40 · FIELD >= 0 · A = B · BETWEEN 0 AND 100
    [VALUE] IN ('A','B') · REGEX MATCH ^…$ · UNIQUE (A, B) · IS_VALID_DATE
    EXISTS IN TABLE [(COLS)] [WHERE TABLE.X = Y AND …]   (TABLE: a sheet of the same file or a config table)

Blank handling follows SQL: a comparison with a blank value is "unknown" and is not reported, so a
blank only fails a rule that asks for a value. After THEN the requirement must be met, so there a
blank does fail. Anything the parser does not fully understand is reported as "not run".
"""

from __future__ import annotations

import re
from datetime import datetime
from typing import Any, Callable, NamedTuple

import pandas as pd

from app.services.eda_quality import _SAP_TABLE_PRIMARY_KEYS as SAP_TABLE_PRIMARY_KEYS
from app.services.material_prechecks import parse_number
from app.services.precheck_core import ResultBuilder, SourceWorkbook, by_unique, norm


# Key column of common config tables, for "EXISTS IN T006" without a column name
DEFAULT_KEY = {"T006": "MSEHI", "T005": "LAND1", "T002": "SPRAS", "T001W": "WERKS", "TSPA": "SPART",
               "T134": "MTART", "T137": "MBRSH", "T023": "MATKL", "TCURC": "WAERS", "T001": "BUKRS"}


class RuleNotRunnable(Exception):
    """The rule cannot be evaluated; the message tells the user why."""


class MissingData(RuleNotRunnable):
    """The condition is fine, but a sheet or column it needs is not in the file."""

    def __init__(self, message: str, is_column: bool = False):
        super().__init__(message)
        self.is_column = is_column


class Truth(NamedTuple):
    """Three-valued logic: rows in neither mask are unknown."""
    true: pd.Series
    false: pd.Series


class Operand(NamedTuple):
    values: pd.Series
    kind: str           # column | text | number | date
    literal: str = ""


# ── Tokens ─────────────────────────────────────────────────────────────────

_TOKEN = re.compile(r"""
    \s*(?:
      (?P<str>'[^']*'|"[^"]*")
    | (?P<date>\d{4}-\d{2}-\d{2}(?!\d))
    | (?P<num>[+-]?\d+(?:\.\d+)?(?![A-Za-z0-9_]))
    | (?P<id>[A-Za-z_][A-Za-z0-9_]*(?:[.\-][A-Za-z_][A-Za-z0-9_]*)?)
    | (?P<op><=|>=|<>|!=|==|=|<|>|\(|\)|,)
    )""", re.X)
_REGEX_HEAD = re.compile(r"\s*(?:REGEX(?:\s+MATCH(?:ES)?)?|MATCHES)\s+(?=['\"^])", re.I)
_REGEX_BODY = re.compile(r"""'(?P<q>.*?)'(?=\s|\)|$)|"(?P<d>.*?)"(?=\s|\)|$)|(?P<b>\^.*?\$)(?=\s|$)""")
_KEYWORDS = {"AND", "OR", "NOT", "NULL", "IS", "IN", "IF", "THEN", "BETWEEN", "EXISTS", "WHERE", "UNIQUE",
             "VALUE", "LENGTH", "TRIM", "UPPER", "CURRENT_DATE", "TODAY", "IS_VALID_DATE"}


def tokenize(text: str) -> list[tuple[str, str]]:
    tokens, pos, text = [], 0, text.strip().rstrip(";")
    while pos < len(text):
        if (head := _REGEX_HEAD.match(text, pos)):
            body = _REGEX_BODY.match(text, head.end())
            if not body:
                raise RuleNotRunnable("The regular expression in the condition could not be read")
            tokens.append(("regex", next(g for g in body.groups() if g is not None)))
            pos = body.end()
        else:
            m = _TOKEN.match(text, pos)
            if not m:
                if not text[pos:].strip():
                    break
                raise RuleNotRunnable(f"Condition not understood near “{text[pos:pos + 30].strip()}”")
            kind, value = m.lastgroup, m.group(m.lastgroup)
            if kind == "id" and value.upper() in _KEYWORDS:
                kind, value = "kw", value.upper()
            tokens.append((kind, value[1:-1] if kind == "str" else value))
            pos = m.end()
        while pos < len(text) and text[pos].isspace():
            pos += 1
    return tokens


# ── Value helpers ──────────────────────────────────────────────────────────

_DATE_FORMATS = ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%Y%m%d", "%Y.%m.%d", "%d.%m.%Y", "%Y/%m/%d")


def parse_date(value: str) -> datetime | None:
    value = re.sub(r"(\d{2}:\d{2}:\d{2})\.\d+$", r"\1", value)  # drop fractional seconds
    for fmt in _DATE_FORMATS:
        if fmt == "%Y%m%d" and not re.fullmatch(r"\d{8}", value):
            continue
        try:
            return datetime.strptime(value, fmt)
        except ValueError:
            pass
    return None


def _as_float(value: str) -> float:
    number = parse_number(value) if value else None
    return float("nan") if number is None else float(number)


def _as_day(value: str) -> float:
    parsed = parse_date(value) if value else None
    return float("nan") if parsed is None else parsed.toordinal() + (parsed.hour * 3600 + parsed.minute * 60 + parsed.second) / 86400


_ORDER: dict[str, Callable[[pd.Series, pd.Series], pd.Series]] = {
    "<": lambda a, b: a < b, "<=": lambda a, b: a <= b, ">": lambda a, b: a > b, ">=": lambda a, b: a >= b,
}


# ── Parser / evaluator ─────────────────────────────────────────────────────

class ConditionEvaluator:
    """Recursive-descent parser that evaluates a condition over all rows of one sheet."""

    def __init__(self, wb: SourceWorkbook, sheet: str, table: str, field: str):
        self.wb, self.sheet, self.table, self.field = wb, sheet, table, field
        self.index = wb.frames[sheet].index
        self.tokens: list[tuple[str, str]] = []
        self.pos = 0

    def evaluate(self, condition: str) -> Truth:
        self.tokens, self.pos = tokenize(condition), 0
        if not self.tokens:
            raise RuleNotRunnable("The rule has no condition")
        result = self._statement()
        if self.pos < len(self.tokens):
            raise RuleNotRunnable(f"Condition not understood near “{self.tokens[self.pos][1]}”")
        return result

    # Token access
    def _peek(self, offset: int = 0) -> tuple[str, str]:
        i = self.pos + offset
        return self.tokens[i] if i < len(self.tokens) else ("end", "")

    def _accept(self, kind: str, value: str | None = None) -> str | None:
        token = self._peek()
        if token[0] == kind and (value is None or token[1] == value):
            self.pos += 1
            return token[1]
        return None

    def _expect(self, kind: str, value: str | None = None) -> str:
        found = self._accept(kind, value)
        if found is None:
            raise RuleNotRunnable(f"Condition not understood near “{self._peek()[1] or 'end of text'}”")
        return found

    # Logic
    def _statement(self) -> Truth:
        if self._accept("kw", "IF"):
            when = self._or()
            self._expect("kw", "THEN")
            then = self._or()
            return Truth(~when.true | then.true, when.true & ~then.true)
        return self._or()

    def _or(self) -> Truth:
        left = self._and()
        while self._accept("kw", "OR"):
            right = self._and()
            left = Truth(left.true | right.true, left.false & right.false)
        return left

    def _and(self) -> Truth:
        left = self._primary()
        while self._accept("kw", "AND"):
            right = self._primary()
            left = Truth(left.true & right.true, left.false | right.false)
        return left

    def _primary(self) -> Truth:
        kind, value = self._peek()
        if (kind, value) == ("op", "("):
            self.pos += 1
            inner = self._or()
            self._expect("op", ")")
            return inner
        if kind == "kw":
            if value == "EXISTS":
                return self._exists()
            if value == "UNIQUE":
                return self._unique()
            if value == "IS_VALID_DATE":
                self.pos += 1
                values = self._subject().values
                ok = by_unique(values, lambda v: parse_date(v) is not None).astype(bool)
                return Truth(ok, ~ok & (values != ""))
            if value in ("NOT", "NULL", "IS", "IN", "BETWEEN"):
                return self._predicate(self._subject())
            if value == "VALUE":
                self.pos += 1
                return self._predicate(self._subject())
        if kind == "regex" or (kind == "op" and value in ("<", "<=", ">", ">=", "=", "==", "<>", "!=")):
            return self._predicate(self._subject())
        return self._predicate(self._operand())

    def _predicate(self, left: Operand) -> Truth:
        kind, value = self._peek()
        blank = left.values == ""
        if kind == "regex":
            self.pos += 1
            try:
                rx = re.compile(value)
            except re.error as exc:
                raise RuleNotRunnable(f"Invalid regular expression: {exc}") from exc
            ok = by_unique(left.values, lambda v: bool(rx.search(v))).astype(bool)
            return Truth(ok & ~blank, ~ok & ~blank)
        if kind == "op" and value in ("<", "<=", ">", ">=", "=", "==", "<>", "!="):
            self.pos += 1
            return self._compare(left, value, self._operand())
        self._accept("kw", "IS")
        negate = self._accept("kw", "NOT") is not None
        if self._accept("kw", "NULL"):
            return Truth(~blank, blank) if negate else Truth(blank, ~blank)
        if self._accept("kw", "IN"):
            allowed = set(self._list())
            found = left.values.isin(allowed)
            known = ~blank | ("" in allowed)
            result = Truth(found & known, ~found & known)
        elif self._accept("kw", "BETWEEN"):
            low = self._operand()
            self._expect("kw", "AND")
            high = self._operand()
            a, b = self._compare(left, ">=", low), self._compare(left, "<=", high)
            result = Truth(a.true & b.true, a.false | b.false)
        else:
            raise RuleNotRunnable(f"Condition not understood near “{self._peek()[1] or 'end of text'}”")
        return Truth(result.false, result.true) if negate else result

    def _list(self) -> list[str]:
        self._expect("op", "(")
        items = []
        while True:
            kind, value = self._peek()
            if kind not in ("str", "num", "id", "date"):
                raise RuleNotRunnable("The value list in the condition could not be read")
            self.pos += 1
            items.append(value.strip())
            if self._accept("op", ")"):
                return items
            self._expect("op", ",")

    def _compare(self, left: Operand, op: str, right: Operand) -> Truth:
        a, b = left.values, right.values
        blank_a, blank_b = a == "", b == ""
        if op in ("=", "==", "<>", "!="):
            equal = a == b
            if "number" in (left.kind, right.kind):
                equal = equal | (a.pipe(by_unique, _as_float) == b.pipe(by_unique, _as_float))
            elif "date" in (left.kind, right.kind):
                equal = equal | (a.pipe(by_unique, _as_day) == b.pipe(by_unique, _as_day))
            both_columns = left.kind == right.kind == "column"
            against_blank = "" in (left.literal, right.literal) and not both_columns and (
                (left.kind == "text" and left.literal == "") or (right.kind == "text" and right.literal == ""))
            # Column against column: one side blank is a real difference. Against a literal it is unknown.
            known = pd.Series(True, index=self.index) if both_columns or against_blank else ~(blank_a | blank_b)
            truth = Truth(equal & known, ~equal & known)
            return truth if op in ("=", "==") else Truth(truth.false, truth.true)
        known = ~(blank_a | blank_b)
        use_dates = "date" in (left.kind, right.kind) or any(
            o.kind == "text" and parse_date(o.literal) for o in (left, right))
        if not use_dates and left.kind == right.kind == "column":
            use_dates = by_unique(a[known], _as_float).isna().any() and by_unique(a[known], _as_day).notna().any()
        convert = _as_day if use_dates else _as_float
        x, y = by_unique(a, convert).astype(float), by_unique(b, convert).astype(float)
        ok = _ORDER[op](x, y)
        return Truth(ok & known, ~ok & known)  # an unreadable number or date counts as a violation

    # Operands
    def _constant(self, value: str, kind: str) -> Operand:
        return Operand(pd.Series(value, index=self.index, dtype=object), kind, value)

    def _subject(self) -> Operand:
        return Operand(self._column(self.field), "column")

    def _operand(self) -> Operand:
        kind, value = self._peek()
        self.pos += 1
        if kind == "str":
            return self._constant(value.strip(), "text")
        if kind == "num":
            return self._constant(value, "number")
        if kind == "date":
            return self._constant(value, "date")
        if kind == "kw" and value in ("CURRENT_DATE", "TODAY"):
            if self._accept("op", "("):
                self._expect("op", ")")
            return self._constant(datetime.now().strftime("%Y-%m-%d"), "date")
        if kind == "kw" and value in ("LENGTH", "TRIM", "UPPER"):
            inner = self._subject()
            if self._accept("op", "("):
                inner = self._operand()
                self._expect("op", ")")
            if value == "TRIM":  # values are already trimmed
                return inner
            if value == "UPPER":
                return Operand(inner.values.str.upper(), inner.kind, inner.literal.upper())
            return Operand(inner.values.map(lambda v: str(len(v)) if v else "").astype(object), "number")
        if kind == "id":
            return Operand(self._column(value), "column")
        raise RuleNotRunnable(f"Condition not understood near “{value or 'end of text'}”")

    def _column(self, name: str) -> pd.Series:
        qualifier, _, field = name.replace("-", ".").rpartition(".")
        if qualifier and norm(qualifier) not in (norm(self.table), norm(self.sheet)):
            other = self.wb.find_reference(qualifier)
            if other is None:
                raise MissingData(f"Sheet {qualifier} is not in this file")
            if other != self.sheet:
                values = self.wb.lookup(self.sheet, other, field)
                if values is None:
                    raise RuleNotRunnable(f"{qualifier}.{field} cannot be matched to sheet {self.sheet}")
                return values
        values = self.wb.field(self.sheet, field)
        if values is None:
            raise MissingData(f"Column {field or '(empty)'} is not in sheet {self.sheet}", is_column=True)
        return values

    # Set-based checks
    def _unique(self) -> Truth:
        self._expect("kw", "UNIQUE")
        names = self._list() if self._peek() == ("op", "(") else [self.field]
        columns = [self._column(n) for n in names]
        key = pd.concat(columns, axis=1, keys=range(len(columns)))
        complete = (key != "").all(axis=1)
        duplicate = key.duplicated(keep=False)
        return Truth(complete & ~duplicate, complete & duplicate)

    def _exists(self) -> Truth:
        self._expect("kw", "EXISTS")
        self._expect("kw", "IN")
        table, _, table_field = self._expect("id").replace("-", ".").partition(".")
        pairs: list[tuple[str, Operand]] = []       # (reference column, row value)
        if self._peek() == ("op", "("):
            names = self._list()
            pairs = [(names[0], self._subject())] if len(names) == 1 else [
                (n, Operand(self._column(n), "column")) for n in names]
        covers_subject = bool(pairs)
        if self._accept("kw", "WHERE"):
            while True:
                ref_name = self._expect("id").replace("-", ".").rpartition(".")[2]
                self._expect("op", "=")
                is_subject = self._peek()[0] == "id" and \
                    norm(self._peek()[1].replace("-", ".").rpartition(".")[2]) == norm(self.field)
                pairs.append((ref_name, self._operand()))
                covers_subject = covers_subject or is_subject
                if self._peek() == ("kw", "AND") and self._peek(1)[0] == "id" and self._peek(2) == ("op", "="):
                    self.pos += 1
                    continue
                break
        ref = self.wb.find_reference(table)
        if ref is None:
            raise MissingData(f"Reference table {table} is not in this file or the project's config tables — "
                              "upload it under Config tables in Run checks to run this rule")
        if not covers_subject:
            ref_field = table_field or self.field
            if self.wb.find_column(ref, ref_field) is None:
                ref_field = DEFAULT_KEY.get(table.upper(), ref_field)
            pairs.append((ref_field, self._subject()))
        ref_columns = []
        for name, _ in pairs:
            column = self.wb.field(ref, name)
            if column is None:
                raise RuleNotRunnable(f"Column {name} is not in reference sheet {ref}")
            ref_columns.append(column)
        allowed = set(zip(*ref_columns))
        rows = [operand.values for _, operand in pairs]
        found = pd.Series([key in allowed for key in zip(*rows)], index=self.index, dtype=bool)
        known = pd.Series(True, index=self.index)
        for values in rows:
            known &= values != ""
        return Truth(found & known, ~found & known)


# ── Runner ─────────────────────────────────────────────────────────────────

_DEFAULT_CONDITION = {"mandatory": "NOT NULL", "uniqueness": "UNIQUE"}


def _target_sheet(wb: SourceWorkbook, rule: dict[str, Any]) -> str:
    tables = [t.strip() for t in re.split(r"[/,+]", rule.get("table_name") or "") if t.strip()]
    names = [rule.get("sheet_name") or "", *tables]
    for name in names:
        if (sheet := wb.find_sheet(name)):
            return sheet
    # A flat extract such as "Sheet1" may hold any table: accept it when it carries the table's key field.
    # A sheet named after other SAP tables is not a match, even if it shares a column (e.g. SPART).
    if len(wb.frames) == 1:
        sheet = next(iter(wb.frames))
        names_a_table = any(t in SAP_TABLE_PRIMARY_KEYS for t in re.findall(r"[A-Z0-9]+", sheet.upper()))
        keys = [SAP_TABLE_PRIMARY_KEYS[t.upper()][0] for t in tables if t.upper() in SAP_TABLE_PRIMARY_KEYS]
        if not names_a_table and all(wb.find_column(sheet, k) for k in keys):
            return sheet
    raise RuleNotRunnable(f"Sheet {' / '.join(n for n in names if n) or '(not set)'} is not in this file")


def run_rules(wb: SourceWorkbook, rules: list[dict[str, Any]], out: ResultBuilder) -> None:
    for rule in rules:
        field = (rule.get("field_name") or "").strip()
        condition = (rule.get("condition") or "").strip() or _DEFAULT_CONDITION.get(rule.get("rule_type", ""), "")
        common = {
            "severity": (rule.get("severity") or "medium").lower(), "source": "rule",
            "group": rule.get("domain") or "", "key": f"rule:{rule['rule_id']}",
            "condition": condition, "rule_type": rule.get("rule_type") or "custom",
        }
        check_id, name = rule.get("error_number") or rule["rule_id"], rule.get("rule_name") or "Unnamed rule"
        sheet = ""
        try:
            sheet = _target_sheet(wb, rule)
            if not len(wb.frames[sheet]):
                raise RuleNotRunnable(f"Sheet {sheet} has no data rows")
            truth = ConditionEvaluator(wb, sheet, rule.get("table_name") or "", field).evaluate(condition)
            values = wb.field(sheet, field)
            if values is None:  # composite field such as "KUNNR + BP_ROLE"
                parts = [wb.field(sheet, p) for p in re.split(r"[,+/]", field)]
                parts = [p for p in parts if p is not None]
                values = parts[0] if parts else wb.object_key(sheet)
                for p in parts[1:]:
                    values = values + " | " + p
            out.check(check_id, name, field, sheet, truth.false, values,
                      detail=rule.get("error_message") or f"Violates: {condition}", **common)
        except RuleNotRunnable as exc:
            out.not_run(check_id, name, field, str(exc), sheet=sheet, **common)
