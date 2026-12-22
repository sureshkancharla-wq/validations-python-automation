"""Plans the AI calls for rule generation and cleans up what comes back.

One call for a whole file returns only a handful of rules, because answers are limited in length. The work is split
into small groups of columns plus one call for rules across columns; the results are merged, checked against the
rule runner's own parser, and rules that already exist are left out.
"""

from __future__ import annotations

import re
from typing import Any, Iterable, NamedTuple

import pandas as pd

from app.services import sap_fields
from app.services.precheck_core import SourceWorkbook, alias_names, norm
from app.services.rule_runner import ConditionEvaluator, MissingData, RuleNotRunnable

COLUMNS_PER_CALL = 10
SUB_TOPICS_PER_CALL = 2
MAX_RULES = 300

RULE_TYPES = {"mandatory", "format", "range", "uniqueness", "referential", "consistency", "completeness", "custom"}
SEVERITIES = ("critical", "high", "medium", "low")
_TEXT_KEYS = ("rule_name", "description", "field_name", "table_name", "rule_type", "condition", "expected_value",
              "error_number", "error_message", "severity", "sheet_name")
_PREFIX = {"material_master": "MM", "vendor_master": "VM", "customer_master": "CM", "asset_master": "AM",
           "gl_account": "GL", "cost_center": "CC", "profit_center": "PC", "employee_master": "EM"}

SYSTEM_PROMPT = """\
You are a senior SAP data migration consultant. You write DATA VALIDATION RULES that a program runs against every row
of the user's file before it is loaded into SAP.

OUTPUT: only a JSON array, no markdown and no commentary. If nothing applies, return []. Each element has exactly these keys:
{
  "rule_name":      "Short, specific name (max 60 characters)",
  "description":    "What is checked and what goes wrong in SAP if it is violated (1-2 sentences)",
  "field_name":     "The column the rule checks, spelled exactly as in the file",
  "table_name":     "SAP table of the field, e.g. MARA, LFA1, KNA1",
  "rule_type":      "mandatory | format | range | uniqueness | referential | consistency | completeness | custom",
  "condition":      "What a VALID row satisfies, in the condition language below",
  "expected_value": "Readable summary of valid values, e.g. 'KG, LB, G or OZ'",
  "error_number":   "",
  "error_message":  "What the user should fix, naming the field",
  "severity":       "critical | high | medium | low",
  "sheet_name":     "Sheet the column belongs to, or empty"
}

CONDITION LANGUAGE. Use only these forms; anything else cannot be run:
  NOT NULL
  LENGTH <= 40                    LENGTH = 4
  IN ('A', 'B', 'C')              NOT IN ('TEST', 'DUMMY')
  >= 0                            BETWEEN 0 AND 100
  REGEX MATCH ^[A-Z0-9-]{1,40}$   (the pattern is part of the condition, starts with ^ and ends with $)
  UNIQUE                          UNIQUE (MATNR, WERKS)
  IS_VALID_DATE
  EXISTS IN T006                  (reference table: a sheet of the file or a config table of the project)
  NTGEW <= BRGEW                  other columns by name; also = <> < > >=
  IF NTGEW > 0 THEN GEWEI IS NOT NULL
  IF MTART = 'HALB' THEN LENGTH(MATNR) <= 18
  Parts can be joined with AND, OR and parentheses. Text is quoted with single quotes, numbers and dates are not.
  A condition without a field name applies to field_name. Blank values pass every form except NOT NULL, so do not
  add "OR IS NULL".

WHAT MAKES A GOOD RULE
- It checks ONE thing. Write separate rules for presence, length or format, allowed values, reference table, range and
  uniqueness instead of one combined rule.
- It catches real errors. Every ISSUE in the profile that a condition can express gets a rule.
- It uses SAP knowledge (field length, check table, X/blank flags, units, key fields) together with the observed data.
- Allowed-value lists: include only values that are plausible SAP codes and leave out obvious errors, so that the rule
  reports them. Use a list only for a small, stable code list; otherwise use EXISTS IN the check table.
- Do not make a field mandatory when a noticeable share is blank, unless SAP requires it. Prefer a conditional rule.
- Never copy accidental limits of the data (such as today's longest text or highest value) into a rule.
- Do not repeat a rule in different words, and do not invent columns.

SEVERITY. Use the whole scale; normally fewer than a quarter of the rules are critical:
  critical = SAP cannot create the record: a key or required field is missing, a key is duplicated, a value is too long
  high     = the record loads but breaks a process: unknown code, wrong unit, weight, price or legal data
  medium   = incomplete or inconsistent data that people have to correct later
  low      = naming, formatting or style
"""


class Call(NamedTuple):
    """One AI request."""
    label: str              # shown when the call fails
    sheet: str
    columns: list[str]      # every column of the sheet, to validate conditions
    message: str


def split_columns(block: str, size: int = COLUMNS_PER_CALL) -> tuple[str, list[list[str]]]:
    """Separate a sheet's profile text into its head and groups of column lines."""
    lines = block.splitlines()
    head = "\n".join(line for line in lines if not line.startswith("- "))
    columns = [line for line in lines if line.startswith("- ")]
    return head, [columns[i:i + size] for i in range(0, len(columns), size)]


def column_name(line: str) -> str:
    return line[2:].split(" | ", 1)[0]


_ALL_WORDS = re.compile(r"\b(all|every|each|complete|full|entire|whole|comprehensive|any)\b", re.I)


def mentioned_columns(prompt: str, columns: Iterable[str]) -> set[str]:
    """Columns the user names, by technical name or SAP meaning; empty when the request is general."""
    if _ALL_WORDS.search(prompt):
        return set()
    text = " " + re.sub(r"[^a-z0-9_]+", " ", prompt.lower()) + " "
    found = set()
    for column in columns:
        field = sap_fields.lookup(column)
        names = [column.lower()]
        if field:
            names.append(re.sub(r"[^a-z0-9_]+", " ", field.label.lower()).strip())
            names += [f.lower() for f, known in sap_fields.FIELDS.items() if known is field]
        if any(len(name) >= 3 and re.search(rf" {re.escape(name)}s? ", text) for name in names):
            found.add(column)
    return found


def amount_text(count: int, calls: int) -> str:
    """How many rules one call should return. A count of 0 leaves it to the data."""
    if count:
        share = -(-count // calls)
        return f"Return the {share} most valuable rules for this part." if calls > 1 else f"Return exactly {count} rules."
    return ("Be complete: go through the part line by line and write every rule that would catch a real error, "
            "normally 2 to 5 per column. Skip a column only if nothing meaningful can be checked.")


def plan_profile_calls(request: str, header: str, sheets: list[tuple[str, str]], prompt: str, count: int) -> list[Call]:
    """Calls for a profiled file: groups of columns, then rules across the columns of each sheet."""
    parts: list[tuple[str, str, list[str], str]] = []
    names = {sheet: [column_name(line) for group in split_columns(block)[1] for line in group] for sheet, block in sheets}
    focus = mentioned_columns(prompt, {c for columns in names.values() for c in columns})
    for sheet, block in sheets:
        head, _ = split_columns(block)
        lines = [line for line in block.splitlines()
                 if line.startswith("- ") and (not focus or column_name(line) in focus)]
        if not lines:
            continue
        groups = [lines[i:i + COLUMNS_PER_CALL] for i in range(0, len(lines), COLUMNS_PER_CALL)]
        for n, group in enumerate(groups, start=1):
            title = head.splitlines()[0] if head else f'### Sheet "{sheet}"'
            part = (f"{title}\n" + "\n".join(group) + "\n\nTASK: rules for each of the columns listed above, one column "
                    "at a time. Rules that compare columns are handled separately.")
            parts.append((f"{sheet} ({n}/{len(groups)})" if len(groups) > 1 else sheet, sheet, names[sheet], part))
        if len(lines) > 1:
            summary = "\n".join(" | ".join(line.split(" | ")[:4]) for line in lines)
            part = (f"{head}\n{summary}\n\nTASK: only rules that involve two or more columns: conditional fields, units that "
                    "belong to a quantity, net/gross and minimum/maximum, date order, field combinations that depend on a type "
                    "or status, composite uniqueness. Do not return checks of a single column or two versions of one rule; they are "
                    "written elsewhere. Check each RELATIONSHIP: keep those that make sense in SAP and ignore "
                    "coincidences of this file.")
            parts.append((f"{sheet} (across columns)", sheet, names[sheet], part))
    amount = amount_text(count, max(len(parts), 1))
    only = ("" if focus else "\nIf the user request is about something these columns do not cover, return [].")
    return [Call(label, sheet, columns, f"{request}\n\n{header}\n\n{part}\n{amount}{only}\nSet sheet_name to \"{sheet}\".")
            for label, sheet, columns, part in parts]


def plan_general_calls(request: str, sub_topics: list[str], prompt: str, count: int) -> list[Call]:
    """Calls without a profile: a few sub-topics each, or a single one for a specific request."""
    specific = bool(mentioned_columns(prompt, sap_fields.FIELDS)) or 0 < count <= 10 or len(sub_topics) <= 1
    groups = [sub_topics] if specific else [
        sub_topics[i:i + SUB_TOPICS_PER_CALL] for i in range(0, len(sub_topics), SUB_TOPICS_PER_CALL)]
    if count:
        amount = amount_text(count, len(groups))
    else:
        amount = "Write every rule that would catch a real error, normally 8 to 15."
    calls = []
    for group in groups:
        part = f"PART: {', '.join(group)}\n" if group else ""
        only = "\nIf the user request is about something outside this part, return []." if len(groups) > 1 else ""
        calls.append(Call(", ".join(group) or "general", "", [], f"{request}\n\n{part}{amount}{only}"))
    return calls


# ── Cleaning up the answers ────────────────────────────────────────────────

def clean_rule(raw: Any) -> dict[str, Any] | None:
    """Rule with every text field present, known type and severity, and the pattern inside the condition."""
    if not isinstance(raw, dict):
        return None
    rule = {**raw, **{k: str(raw.get(k) if raw.get(k) is not None else "").strip() for k in _TEXT_KEYS}}
    if not (rule["field_name"] and rule["rule_name"]):
        return None
    rule["rule_type"] = rule["rule_type"].lower() if rule["rule_type"].lower() in RULE_TYPES else "custom"
    rule["severity"] = rule["severity"].lower() if rule["severity"].lower() in SEVERITIES else "medium"
    if re.fullmatch(r"REGEX(\s+MATCH(ES)?)?", rule["condition"], re.I) and rule["expected_value"].startswith("^"):
        rule["condition"] = f"REGEX MATCH {rule['expected_value']}"
    rule["rule_name"], rule["field_name"], rule["table_name"] = (
        rule["rule_name"][:300], rule["field_name"][:100], rule["table_name"][:100])
    return rule


def condition_problem(rule: dict[str, Any], columns: list[str]) -> str:
    """Why the rule runner could not execute the condition; empty when it can.

    A reference table that is not in the file is no problem here: the rule runs as soon as it is added. Columns are
    only checked when the file's columns are known.
    """
    if not rule["condition"]:
        return "The rule has no condition"
    names = columns or [rule["field_name"]]
    frame = pd.DataFrame({c: ["1"] for c in dict.fromkeys(names)}, dtype=object)
    sheet = rule["sheet_name"] or rule["table_name"] or "Sheet1"
    try:
        evaluator = ConditionEvaluator(SourceWorkbook({sheet: frame}), sheet, rule["table_name"], rule["field_name"])
        evaluator.evaluate(rule["condition"])
    except MissingData as exc:
        return str(exc) if columns and exc.is_column else ""
    except RuleNotRunnable as exc:
        return str(exc)
    return ""


def _identity(rule: dict[str, Any]) -> tuple[str, frozenset[str], str]:
    condition = re.sub(r"\s+", " ", str(rule.get("condition") or "")).strip()
    if not condition.upper().startswith("REGEX"):
        condition = condition.upper().replace('"', "'").replace(" ,", ",").replace(", ", ",")
    field = str(rule.get("field_name") or "")
    condition = re.sub(rf"^{re.escape(field.upper())} (?:IS )?(?=NOT NULL|IN |NOT IN |LENGTH|REGEX|BETWEEN|[<>=])", "", condition)
    return norm(rule.get("sheet_name") or ""), frozenset(alias_names(field)), condition


class Merged(NamedTuple):
    rules: list[dict[str, Any]]   # new rules, and changed versions of saved rules (marked with "updates")
    known: int                    # left out: already saved and switched on
    switched_off: int             # left out: the user switched the saved rule (or that kind of check) off
    updates: int                  # rules that replace the condition of a saved rule


def _check_kind(rule: dict[str, Any]) -> tuple[frozenset[str], str] | None:
    """Field and kind of a simple check (allowed values, length, range, pattern, bound), so a new version of a saved
    check can be recognised; None for combined or conditional checks."""
    _, fields, condition = _identity(rule)
    if not str(rule.get("field_name") or "").strip() or re.search(r"\b(?:AND|OR|IF|THEN)\b", condition, re.I):
        return None
    m = re.match(r"(NOT IN|IN|LENGTH|BETWEEN|REGEX|NOT NULL|IS_VALID_DATE|[<>])(?![A-Z_])", condition, re.I)
    if not m:
        return None
    kind = m.group(1).upper()
    if kind in "<>":
        if not re.match(r"[<>]=?\s*-?\d", condition):
            return None            # a comparison with another column
        kind = "LOWER BOUND" if kind == ">" else "UPPER BOUND"
    return fields, kind


def merge(rules: list[dict[str, Any]], existing: list[dict[str, Any]]) -> Merged:
    """Rules without repeats, measured against the library.

    Saved rules the user switched off are never suggested again, nor other checks of the same kind on that field.
    A check that differs from a saved one only in its values (e.g. a longer list of allowed values) becomes an update
    of the saved rule instead of a second rule.
    """
    active = [r for r in existing if r.get("is_active", True)]
    off = [r for r in existing if not r.get("is_active", True)]
    exact_on, exact_off = {_identity(r)[1:] for r in active}, {_identity(r)[1:] for r in off}
    kind_on: dict[Any, list[dict[str, Any]]] = {}
    for r in active:
        if (key := _check_kind(r)) and r.get("rule_id"):
            kind_on.setdefault(key, []).append(r)
    kind_off = {key for r in off if (key := _check_kind(r))}
    seen: set[Any] = set()
    claimed: set[str] = set()
    kept: list[dict[str, Any]] = []
    known = switched_off = 0
    for rule in rules:
        identity = _identity(rule)
        if identity in seen:
            continue
        seen.add(identity)
        key = _check_kind(rule)
        if identity[1:] in exact_on:
            known += 1
            continue
        targets = kind_on.get(key, []) if key else []
        if identity[1:] in exact_off or (key in kind_off and not targets):
            switched_off += 1
            continue
        if len(targets) == 1:
            if targets[0]["rule_id"] in claimed:
                continue           # one update per saved rule
            old = targets[0]
            claimed.add(old["rule_id"])
            rule["updates"] = {"rule_id": old["rule_id"], "error_number": old.get("error_number") or "",
                               "rule_name": old.get("rule_name") or "", "condition": old.get("condition") or ""}
        kept.append(rule)
    return Merged(kept, known, switched_off, sum("updates" in r for r in kept))


def switched_off_note(existing: list[dict[str, Any]], columns: Iterable[str]) -> str:
    """Tells the AI which saved checks on these columns the user switched off, so it does not bring them back."""
    wanted = {a for c in columns for a in alias_names(c)}
    off = [r for r in existing if not r.get("is_active", True)
           and (not wanted or alias_names(r.get("field_name") or "") & wanted)]
    if not off:
        return ""
    lines = "\n".join(f"- {r.get('field_name') or '(no field)'}: {r.get('rule_name')} | {r.get('condition') or ''}"
                       for r in off[:40])
    return ("\n\nSWITCHED OFF BY THE USER (not needed for this data). Do not return these checks again, neither reworded "
            f"nor with other values:\n{lines}")


def limit(rules: list[dict[str, Any]], count: int) -> list[dict[str, Any]]:
    """The most severe rules when the user asked for a number, in their original order."""
    top = count or MAX_RULES
    if len(rules) <= top:
        return rules
    ranked = sorted(range(len(rules)), key=lambda i: SEVERITIES.index(rules[i]["severity"]))[:top]
    return [rules[i] for i in sorted(ranked)]


def number(rules: list[dict[str, Any]], domain: str, existing: list[dict[str, Any]]) -> None:
    """Consecutive error numbers that continue after those in the library."""
    prefix = _PREFIX.get(domain, "R")
    used = [int(m.group(1)) for r in existing if (m := re.fullmatch(rf"{prefix}-(\d{{1,6}})", r.get("error_number") or ""))]
    fresh = [r for r in rules if "updates" not in r]
    for rule in rules:
        if "updates" in rule and rule["updates"]["error_number"]:
            rule["error_number"] = rule["updates"]["error_number"]     # an update keeps the saved rule's number
        elif "updates" in rule:
            fresh.append(rule)
    for n, rule in enumerate(fresh, start=max(used, default=0) + 1):
        rule["error_number"] = f"{prefix}-{n:03d}"


def drop_saved(rules: list[dict[str, Any]], existing: list[dict[str, Any]]) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Split rules about to be saved into (new, already there): a rule with the same field and condition as a saved
    rule (switched on or off), or as an earlier rule of the same list, is not saved a second time.
    Rules that update a saved rule ("updates") are always kept."""
    saved = {_identity(r)[1:]: r for r in existing}
    seen: set[Any] = set()
    kept: list[dict[str, Any]] = []
    skipped: list[dict[str, Any]] = []
    for rule in rules:
        if "updates" in rule:
            kept.append(rule)
            continue
        key = _identity(rule)[1:]
        if key in saved or key in seen:
            twin = saved.get(key)
            skipped.append({**rule, "saved_as": (twin or {}).get("error_number") or "",
                            "saved_active": bool((twin or {}).get("is_active", True))})
            continue
        seen.add(key)
        kept.append(rule)
    return kept, skipped


def free_numbers(rules: list[dict[str, Any]], domain: str, existing: list[dict[str, Any]]) -> None:
    """Give a new rule the next free error number when its number is missing or already used in the library."""
    taken = {str(r.get("error_number") or "").upper() for r in existing} - {""}
    fresh = []
    for rule in rules:
        num = str(rule.get("error_number") or "").upper()
        if num and num not in taken:
            taken.add(num)
        else:
            fresh.append(rule)
    if fresh:
        number(fresh, domain, existing + [r for r in rules if r not in fresh])


def repair_message(rules: list[tuple[dict[str, Any], str]], columns: list[str]) -> str:
    listed = "\n".join(f'{n}. field_name "{r["field_name"]}", rule "{r["rule_name"]}", condition: {r["condition"]}\n'
                       f"   Problem: {problem}" for n, (r, problem) in enumerate(rules, start=1))
    known = f"Columns of the file: {', '.join(columns)}\n\n" if columns else ""
    return (f"{known}These rules cannot be run. Rewrite each condition in the condition language with the same meaning. If that "
            "is impossible, leave the rule out. Return the corrected rules as complete JSON objects in the same array "
            f"format, keeping rule_name unchanged.\n\n{listed}")
