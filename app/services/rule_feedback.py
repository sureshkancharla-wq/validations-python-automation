"""Bulk feedback on saved rules from pasted text.

Every line names a rule. Struck-through text arrives as ``~~text~~`` (the page converts pasted Word, Excel or web
strikethrough into that form; characters with a combining stroke such as "R̶O̶H̶" are read too):

* a fully struck line strikes the matching rule off (switches it off);
* a partly struck line updates the matching rule: the struck part is taken out;
* a line that matches no saved rule creates a new rule;
* a line without strikethrough that matches a struck-off rule switches it on again.
"""

from __future__ import annotations

import asyncio
import json
import re
from difflib import SequenceMatcher
from typing import Any, Awaitable, Callable, NamedTuple

from app.services import sap_fields
from app.services.precheck_core import norm, same_field
from app.services.rule_generation import SYSTEM_PROMPT, _identity, clean_rule, condition_problem, merge

MATCH_THRESHOLD = 0.72
MAX_LINES = 400
_STROKES = "\u0335\u0336"
_BULLET = re.compile(r"^(\s*(?:~~\s*)?)(?:[-*•▪◦·>]+|\(?\d{1,3}[.)]|[A-Za-z][.)])\s+")   # also inside a leading ~~
_NUMBER = re.compile(r"\b[A-Z]{1,4}-\d{2,6}\b")
_WORD = re.compile(r"[A-Za-z0-9]+")


class Line(NamedTuple):
    n: int
    raw: str                         # as pasted, with ~~ marks
    text: str                        # everything, without marks or bullet
    kept: str                        # what is not struck through
    struck: list[str]                # struck-through parts
    full: bool                       # the whole line is struck through
    numbered: bool = False           # starts with a number or bullet


def _segments(line: str) -> list[tuple[str, bool]]:
    """(text, struck) pieces of one line."""
    merged: list[tuple[str, bool]] = []
    for i, part in enumerate(line.split("~~")):
        j = 0
        while j < len(part):
            char = part[j]
            j += 1
            stroked = False
            while j < len(part) and part[j] in _STROKES:     # combining stroke after the character
                stroked, j = True, j + 1
            if char in _STROKES:
                continue
            struck = i % 2 == 1 or stroked
            if merged and merged[-1][1] == struck:
                merged[-1] = (merged[-1][0] + char, struck)
            else:
                merged.append((char, struck))
    return merged


def parse(text: str) -> list[Line]:
    lines: list[Line] = []
    for raw in text.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        if not _WORD.search(raw.replace("~~", "")):
            continue
        numbered = bool(_BULLET.match(raw.strip()))
        segments = _segments(_BULLET.sub(lambda m: m.group(1).strip(), raw.strip(), count=1))
        whole = "".join(t for t, _ in segments)
        kept = "".join(t for t, s in segments if not s)
        struck = [t.strip() for t, s in segments if s and _WORD.search(t)]
        lines.append(Line(len(lines) + 1, raw.strip(), _tidy(whole), _tidy(kept), struck,
                          bool(struck) and not _WORD.search(kept), numbered))
        if len(lines) >= MAX_LINES:
            break
    return lines


def _tidy(text: str) -> str:
    """Spaces and separators left behind when a struck part is taken out."""
    text = re.sub(r"\s+", " ", text.replace("\t", " | ")).strip()
    text = re.sub(r"\(\s*[,;]\s*", "(", text)
    text = re.sub(r"\s*[,;]\s*(?=[,;)])", "", text)
    text = re.sub(r"\s+([,;:.)])", r"\1", text)
    return text.strip(" ,;:|-")


def _words(text: str) -> list[str]:
    return [w.lower() for w in _WORD.findall(text)]


def _score(line: Line, rule: dict[str, Any]) -> float:
    number = (rule.get("error_number") or "").upper()
    if number and number in _NUMBER.findall(line.text.upper()):
        return 1.0
    name = " ".join(_words(rule.get("rule_name") or ""))
    if not name:
        return 0.0
    best = 0.0
    cells = [line.text, *(c for c in re.split(r"\s\|\s", line.text) if c)]
    for cell in cells:
        words = _words(_NUMBER.sub(" ", cell))
        ratio = SequenceMatcher(None, name, " ".join(words)).ratio()
        name_words = name.split()
        contained = sum(w in words for w in name_words) / len(name_words) if len(name_words) >= 2 else 0.0
        best = max(best, ratio, 0.95 * contained)
    return best


def match(lines: list[Line], rules: list[dict[str, Any]],
          fields: dict[int, str] | None = None) -> dict[int, tuple[dict[str, Any], float]]:
    """Best saved rule for each line by number or name; one rule answers at most one line.

    Under a field heading only rules of that field count, unless the line names the rule's number.
    """
    fields = fields or {}

    def allowed(line: Line, rule: dict[str, Any], score: float) -> bool:
        field = fields.get(line.n)
        return score == 1.0 or not field or same_field(field, rule.get("field_name") or "")

    pairs = sorted(((s, line.n, i) for line in lines for i, rule in enumerate(rules)
                    if (s := _score(line, rule)) >= MATCH_THRESHOLD and allowed(line, rule, s)), reverse=True)
    found: dict[int, tuple[dict[str, Any], float]] = {}
    taken: set[int] = set()
    for score, n, i in pairs:
        if n not in found and i not in taken:
            found[n] = (rules[i], round(score, 2))
            taken.add(i)
    return found


def _remove_words(text: str, parts: list[str]) -> str:
    for part in parts:
        text = re.sub(rf"(?i)(?<![A-Za-z0-9]){re.escape(part)}(?![A-Za-z0-9])", "", text)
    return _tidy(text)


def quick_update(rule: dict[str, Any], line: Line) -> dict[str, Any] | None:
    """Without the AI: struck values that are entries of the rule's list of allowed values are taken out of it."""
    condition = rule.get("condition") or ""
    m = re.search(r"\b(NOT\s+)?IN\s*\(([^()]*)\)", condition, re.I)
    if not m:
        return None
    values = [v.strip() for v in m.group(2).split(",") if v.strip()]
    plain = {v.strip("'\"").upper(): v for v in values}
    struck = [w for part in line.struck for w in re.split(r"[\s,;/|]+", part.strip("'\" ")) if w.strip("'\"")]
    struck = [w.strip("'\"").upper() for w in struck]
    if not struck or not all(w in plain for w in struck):
        return None
    left = [v for v in values if v.strip("'\"").upper() not in struck]
    if not left:
        return None
    new_condition = condition[:m.start(2)] + ", ".join(left) + condition[m.end(2):]
    words = [plain[w].strip("'\"") for w in struck]
    return {"condition": new_condition,
            "rule_name": _remove_words(rule.get("rule_name") or "", words) or rule.get("rule_name") or "",
            "expected_value": _remove_words(rule.get("expected_value") or "", words),
            "description": rule.get("description") or "", "error_message": _remove_words(rule.get("error_message") or "", words)}


_LABELS = {re.sub(r"[^a-z0-9]+", " ", f.label.lower()).strip(): name for name, f in sap_fields.FIELDS.items()}
_CHECK_WORDS = re.compile(r"(?i)\b(must|should|shall|identify|check|validate|ensure|verify|flag|cannot|not|is|are|if|when|only)\b")


def heading_field(line: Line, known_fields: set[str]) -> str:
    """The SAP field a heading line names ("BRGEW", "Gross Weight", "BRGEW - Gross weight"), or ""."""
    if line.numbered or line.struck or len(_words(line.text)) > 6 or _CHECK_WORDS.search(line.text):
        return ""
    for word in re.findall(r"[A-Za-z][A-Za-z0-9_]{2,}", line.text):
        if norm(word) in known_fields or (word.isupper() and sap_fields.lookup(word)):
            return word.upper()
    return _LABELS.get(" ".join(_words(line.text)), "")


def headings(lines: list[Line], rules: list[dict[str, Any]]) -> tuple[set[int], dict[int, str]]:
    """Heading lines, and the field each other line sits under."""
    known = {norm(r.get("field_name") or "") for r in rules} - {""}
    heads: set[int] = set()
    under: dict[int, str] = {}
    field = ""
    for line in lines:
        name = heading_field(line, known)
        if name:
            heads.add(line.n)
            field = name
        elif field:
            under[line.n] = field
    return heads, under


def _says_nothing_new(line: Line, rule: dict[str, Any]) -> bool:
    known = set(_words(" ".join(str(rule.get(k) or "") for k in
                                ("rule_name", "error_number", "field_name", "condition", "expected_value", "description"))))
    return all(w in known for w in _words(line.text))


def plan(lines: list[Line], rules: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """First pass without the AI. `needs_ai` is "update" (change a matched rule) or "resolve" (find the saved rule
    that checks the same thing, if any, and say what changes)."""
    heads, under = headings(lines, rules)
    matched = match([l for l in lines if l.n not in heads], rules, under)
    actions = []
    for line in lines:
        act: dict[str, Any] = {"line": line.n, "raw": line.raw, "kept": line.kept, "struck": line.struck,
                               "field": under.get(line.n, ""), "score": 0.0, "note": ""}
        if line.n in heads:
            act.update(action="heading", note=f"Field heading: the lines below are about {heading_field(line, {norm(r.get('field_name') or '') for r in rules})}.")
            actions.append(act)
            continue
        rule, score = matched.get(line.n, (None, 0.0))
        act["score"] = score
        if rule:
            _attach(act, rule)
            if line.full:
                act.update(action="strike") if rule.get("is_active", True) else act.update(action="none", note="Already struck off.")
            elif line.struck:
                change = quick_update(rule, line)
                act.update(action="update", after=change, needs_ai="update" if change is None else "")
            elif not rule.get("is_active", True):
                act.update(action="reactivate", note="Listed without strikethrough: switch it on again.")
            elif _says_nothing_new(line, rule):
                act.update(action="none", note="Same as the saved rule.")
            else:
                act.update(action="update", after=None, needs_ai="update")
        else:
            act.update(action="strike" if line.full else "create", after=None, needs_ai="resolve")
        actions.append(act)
    return actions


def _attach(act: dict[str, Any], rule: dict[str, Any]) -> None:
    act.update(rule_id=rule["rule_id"], rule_name=rule.get("rule_name") or "", error_number=rule.get("error_number") or "",
               field_name=rule.get("field_name") or "",
               before={"condition": rule.get("condition") or "", "is_active": rule.get("is_active", True)})


# ── AI requests ────────────────────────────────────────────────────────────
FEEDBACK_SYSTEM = SYSTEM_PROMPT + """

FEEDBACK ON SAVED RULES: when the message lists saved rules and the user's lines, each element of the JSON array is
{"ref": <line number>, "match": "<id of the saved rule that checks the same thing>" or null,
 "rule": <a complete rule object with the keys above> or null} instead of a bare rule object.
"""
_BATCH_LINES = 30
_MAX_RULES_SHOWN = 220
_CALLS_AT_ONCE = 4
Ask = Callable[[str, str], Awaitable[list[Any]]]


def _brief(rule: dict[str, Any]) -> str:
    keys = ("rule_name", "field_name", "table_name", "sheet_name", "condition", "expected_value", "severity", "description")
    return json.dumps({k: rule.get(k) or "" for k in keys}, ensure_ascii=False)


def _line_for_ai(act: dict[str, Any]) -> str:
    return f"{act['line']}. " + (f"[field {act['field']}] " if act["field"] else "") + act["raw"]


def resolve_message(items: list[dict[str, Any]], shown: list[tuple[str, dict[str, Any]]], request: str, profile: str) -> str:
    rules = "\n".join(f"{alias} | {r.get('error_number') or ''} | {r.get('field_name') or ''} | {r.get('rule_name') or ''} | "
                       f"{(r.get('condition') or '')[:160]}{'' if r.get('is_active', True) else ' | STRUCK OFF'}"
                       for alias, r in shown) or "(none)"
    context = f"\n\nDATA PROFILE of the user's file (exact column names):\n{profile[:20_000]}" if profile else ""
    return (f"{request}\n\nSAVED RULES (id | number | field | name | condition):\n{rules}\n\n"
            "THE USER'S LINES. [field X] is the field heading the line sits under; ~~text~~ is struck through:\n"
            + "\n".join(_line_for_ai(a) for a in items) +
            "\n\nFor every line:\n"
            "- match: the id of the saved rule that checks the same thing as the line (same field and the same kind of "
            "check: filled, allowed values, format, range or limit, comparison with another field, unit, reference table), "
            "even when it is worded differently; null when no saved rule checks it. A saved rule that already covers the "
            "line counts as a match.\n"
            "- rule: for a match, the complete updated rule only when the line asks for something the saved rule does not "
            "do (other values, limits, conditions), otherwise null. Without a match, a new rule for the line.\n"
            "- A line that is entirely struck through means the user wants that check switched off: the match matters most "
            "here, so find the saved rule with the same intent (e.g. 'unusually high weights' is an upper limit such as "
            "BRGEW <= 10000; 'negative values' is >= 0). Give the match and rule null; never write a rule for it.\n"
            "- When several saved rules are close, pick the one doing exactly what the line says (a line naming a "
            "reference table such as T006 matches the rule checking against that table, not a filled check).\n"
            "- Struck-through parts of a line are not wanted: leave them out of the rule.\n"
            "Return one element per line." + context)


def update_message(items: list[tuple[dict[str, Any], dict[str, Any]]]) -> str:
    """AI request for updates of matched rules: (action, saved rule) pairs."""
    listed = "\n".join(f"{a['line']}. Saved rule: {_brief(r)}\n   User's text: {_line_for_ai(a)}" for a, r in items)
    return ("The user marked up saved validation rules. Text between ~~ and ~~ is struck through: take that part out of "
            "the rule (for example remove a struck value from a list, or drop a struck condition). Plain text that the "
            "saved rule does not have yet is an addition: add it. Everything else stays as saved.\n"
            "Return one complete rule object per item in the usual JSON array, each with an extra key \"ref\" holding "
            "the item number. Keep field_name, severity and the meaning unless the text changes them.\n\n" + listed)


def by_ref(raw: list[Any]) -> dict[int, dict[str, Any]]:
    out = {}
    for item in raw:
        if isinstance(item, dict):
            try:
                out[int(str(item.get("ref")).strip())] = item
            except ValueError:
                continue
    return out


_COMMON = {"must", "be", "the", "a", "an", "of", "for", "is", "are", "not", "and", "or", "to", "in", "with", "check",
           "validate", "identify", "should", "value", "values", "field", "data", "material"}


def _rules_for(items: list[dict[str, Any]], rules: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Saved rules worth showing for these lines: those on their fields or on fields they name."""
    fields = {a["field"] for a in items if a["field"]}
    words = {norm(w) for a in items for w in re.findall(r"[A-Za-z][A-Za-z0-9_]{2,}", a["raw"])}
    line_words = [set(_words(a["text"] if "text" in a else a["raw"])) - _COMMON for a in items]

    def shares_words(rule: dict[str, Any]) -> bool:
        name = set(_words(rule.get("rule_name") or "")) - _COMMON
        return any(len(name & w) >= 2 for w in line_words)

    picked = [r for r in rules if (f := r.get("field_name") or "") and
              (any(same_field(x, f) for x in fields) or norm(f) in words or shares_words(r))]
    if len(picked) < 5:          # nothing to go by: show everything (within limits)
        picked = rules
    return picked[:_MAX_RULES_SHOWN]


def _same_rule(after: dict[str, Any], saved: dict[str, Any]) -> bool:
    """Same check: the conditions agree once written the same way (field prefix, quotes, spacing, case)."""
    return _identity({**saved, **after, "field_name": saved.get("field_name") or ""})[2] == _identity(saved)[2]


def _settle(act: dict[str, Any], rule: dict[str, Any] | None, new: dict[str, Any] | None, line: Line) -> None:
    """Final action for a line once its saved rule (if any) and the proposed rule (if any) are known."""
    act.pop("needs_ai", None)
    if rule:
        _attach(act, rule)
    if line.full:
        if not rule:
            act.update(action="skip", note="No saved rule checks this, so there is nothing to strike off (it is not created either).")
        elif rule.get("is_active", True):
            act.update(action="strike")
        else:
            act.update(action="none", note="Already struck off.")
        return
    if rule:
        if new and not _same_rule(new, rule):
            act.update(action="reactivate" if not rule.get("is_active", True) else "update",
                       after={k: new[k] for k in ("condition", "rule_name", "expected_value", "description", "error_message") if new.get(k)})
            act["note"] = condition_problem({"table_name": "", **rule, **act["after"], "sheet_name": rule.get("sheet_name") or ""}, [])
        elif not rule.get("is_active", True):
            act.update(action="reactivate", note="Listed without strikethrough: switch it on again.")
        else:
            act.update(action="none", note=f"Already covered by {rule.get('error_number') or 'the saved rule'}.")
        return
    if new:
        act.update(action="create", after=new, field_name=new["field_name"], note=condition_problem(new, []))
    else:
        act.update(action="skip", note="The AI could not turn this line into a rule.")


def _check_new_rules(actions: list[dict[str, Any]], rules: list[dict[str, Any]]) -> None:
    """New rules that the library (or an earlier line) already has become no change, updates or are left out."""
    by_id = {r["rule_id"]: r for r in rules}
    seen: list[dict[str, Any]] = list(rules)
    for act in actions:
        if act["action"] != "create":
            continue
        rule = {**act["after"]}
        merged = merge([rule], seen)
        if merged.known:
            act.update(action="none", note="Already saved: the library has this check.")
        elif merged.switched_off:
            act.update(action="skip", note="Like a rule you struck off, so it is not created.")
        elif merged.rules and "updates" in merged.rules[0]:
            saved = by_id.get(merged.rules[0]["updates"]["rule_id"])
            if saved:
                _attach(act, saved)
                act.update(action="update", after={k: rule[k] for k in ("condition", "expected_value", "description", "error_message") if rule.get(k)},
                           note=f"Same kind of check as {saved.get('error_number') or saved.get('rule_name')}: its values are updated.")
        if act["action"] == "create":
            seen.append({**rule, "rule_id": f"new-{act['line']}", "is_active": True})


async def complete(lines: list[Line], rules: list[dict[str, Any]], ask: Ask, request: str, profile: str = "") -> list[dict[str, Any]]:
    """The whole plan: first pass, then the AI for matching and changes, then the check against the library."""
    actions = plan(lines, rules)
    by_line = {l.n: l for l in lines}
    by_id = {r["rule_id"]: r for r in rules}
    gate = asyncio.Semaphore(_CALLS_AT_ONCE)

    async def call(message: str) -> dict[int, dict[str, Any]]:
        async with gate:
            return by_ref(await ask(FEEDBACK_SYSTEM, message))

    resolve = [a for a in actions if a.get("needs_ai") == "resolve"]
    resolve.sort(key=lambda a: (a["field"], a["line"]))
    batches = [resolve[i:i + _BATCH_LINES] for i in range(0, len(resolve), _BATCH_LINES)]
    shown = [[(f"R{n}", r) for n, r in enumerate(_rules_for(batch, rules), start=1)] for batch in batches]
    updates = [(a, by_id[a["rule_id"]]) for a in actions if a.get("needs_ai") == "update"]
    jobs = [call(resolve_message(b, s, request, profile)) for b, s in zip(batches, shown)]
    if updates:
        jobs.append(call(update_message(updates)))
    answers = await asyncio.gather(*jobs, return_exceptions=True)

    def failed(answer: Any, items: list[dict[str, Any]]) -> bool:
        if isinstance(answer, BaseException):
            detail = getattr(answer, "detail", None) or str(answer)
            for a in items:
                a.pop("needs_ai", None)
                a.update(action="skip", note=f"Needs the AI, which did not answer ({detail}). Try again.")
            return True
        return False

    for batch, aliases, answer in zip(batches, shown, answers):
        if failed(answer, batch):
            continue
        alias_map = dict(aliases)
        for act in batch:
            item = answer.get(act["line"]) or {}
            rule = alias_map.get(str(item.get("match") or "").strip())
            new = clean_rule(item.get("rule"))
            if new:
                new.pop("ref", None)
            _settle(act, rule, new, by_line[act["line"]])
    if updates:
        answer = answers[-1]
        if not failed(answer, [a for a, _ in updates]):
            for act, saved in updates:
                new = clean_rule(answer.get(act["line"]))
                if new:
                    _settle(act, saved, new, by_line[act["line"]])
                else:
                    act.update(action="skip", note="The AI returned no change for this line.")
    for act in actions:
        act.pop("needs_ai", None)
    _check_new_rules(actions, rules)
    return actions
