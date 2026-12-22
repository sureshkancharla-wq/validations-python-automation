"""Bulk feedback on saved rules from pasted text.

Every line names a rule. Struck-through text arrives as ``~~text~~`` (the page converts pasted Word, Excel or web
strikethrough into that form; characters with a combining stroke such as "R̶O̶H̶" are read too):

* a fully struck line strikes the matching rule off (switches it off);
* a partly struck line updates the matching rule: the struck part is taken out;
* a line that matches no saved rule creates a new rule;
* a line without strikethrough that matches a struck-off rule switches it on again.
"""

from __future__ import annotations

import json
import re
from difflib import SequenceMatcher
from typing import Any, NamedTuple

MATCH_THRESHOLD = 0.72
MAX_LINES = 400
_STROKES = "\u0335\u0336"
_BULLET = re.compile(r"^\s*(?:[-*•▪◦·>]+|\(?\d{1,3}[.)]|[A-Za-z][.)])\s+")
_NUMBER = re.compile(r"\b[A-Z]{1,4}-\d{2,6}\b")
_WORD = re.compile(r"[A-Za-z0-9]+")


class Line(NamedTuple):
    n: int
    raw: str                         # as pasted, with ~~ marks
    text: str                        # everything, without marks or bullet
    kept: str                        # what is not struck through
    struck: list[str]                # struck-through parts
    full: bool                       # the whole line is struck through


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
        segments = _segments(_BULLET.sub("", raw.strip(), count=1))
        whole = "".join(t for t, _ in segments)
        kept = "".join(t for t, s in segments if not s)
        struck = [t.strip() for t, s in segments if s and _WORD.search(t)]
        lines.append(Line(len(lines) + 1, raw.strip(), _tidy(whole), _tidy(kept), struck,
                          bool(struck) and not _WORD.search(kept)))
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


def match(lines: list[Line], rules: list[dict[str, Any]]) -> dict[int, tuple[dict[str, Any], float]]:
    """Best saved rule for each line; one rule answers at most one line."""
    pairs = sorted(((s, line.n, i) for line in lines for i, rule in enumerate(rules)
                    if (s := _score(line, rule)) >= MATCH_THRESHOLD), reverse=True)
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


def _says_nothing_new(line: Line, rule: dict[str, Any]) -> bool:
    known = set(_words(" ".join(str(rule.get(k) or "") for k in
                                ("rule_name", "error_number", "field_name", "condition", "expected_value", "description"))))
    return all(w in known for w in _words(line.text))


def plan(lines: list[Line], rules: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """What to do with each line; updates that need the AI and new rules are marked `needs_ai`."""
    matched = match(lines, rules)
    actions = []
    for line in lines:
        rule, score = matched.get(line.n, (None, 0.0))
        act: dict[str, Any] = {"line": line.n, "raw": line.raw, "kept": line.kept, "struck": line.struck,
                               "score": score, "note": ""}
        if rule:
            act.update(rule_id=rule["rule_id"], rule_name=rule.get("rule_name") or "",
                       error_number=rule.get("error_number") or "", field_name=rule.get("field_name") or "",
                       before={"condition": rule.get("condition") or "", "is_active": rule.get("is_active", True)})
        if line.full:
            if not rule:
                act.update(action="skip", note="No saved rule matches this struck-through line.")
            elif rule.get("is_active", True):
                act.update(action="strike")
            else:
                act.update(action="none", note="Already struck off.")
        elif line.struck and rule:
            change = quick_update(rule, line)
            act.update(action="update", after=change, needs_ai=change is None)
        elif rule:
            if not rule.get("is_active", True):
                act.update(action="reactivate", note="Listed without strikethrough: switch it on again.")
            elif _says_nothing_new(line, rule):
                act.update(action="none", note="Same as the saved rule.")
            else:
                act.update(action="update", after=None, needs_ai=True)
        else:
            act.update(action="create", after=None, needs_ai=True)
        actions.append(act)
    return actions


def _brief(rule: dict[str, Any]) -> str:
    keys = ("rule_name", "field_name", "table_name", "sheet_name", "condition", "expected_value", "severity", "description")
    return json.dumps({k: rule.get(k) or "" for k in keys}, ensure_ascii=False)


def update_message(items: list[tuple[dict[str, Any], dict[str, Any]]]) -> str:
    """AI request for updates: (action, saved rule) pairs."""
    listed = "\n".join(f"{a['line']}. Saved rule: {_brief(r)}\n   User's text: {a['raw']}" for a, r in items)
    return ("The user marked up saved validation rules. Text between ~~ and ~~ is struck through: take that part out of "
            "the rule (for example remove a struck value from a list, or drop a struck condition). Plain text that the "
            "saved rule does not have yet is an addition: add it. Everything else stays as saved.\n"
            "Return one complete rule object per item in the usual JSON array, each with an extra key \"ref\" holding "
            "the item number. Keep field_name, severity and the meaning unless the text changes them.\n\n" + listed)


def create_message(actions: list[dict[str, Any]], request: str, profile: str) -> str:
    listed = "\n".join(f"{a['line']}. {a['kept']}" for a in actions)
    context = f"\n\nDATA PROFILE of the user's file (use its exact column names):\n{profile[:30_000]}" if profile else ""
    return (f"{request}\n\nWrite exactly one validation rule for each numbered line below; the line says what to check. "
            "Return the usual JSON array with an extra key \"ref\" holding the line number in each object.\n\n"
            f"{listed}{context}")


def by_ref(raw: list[Any]) -> dict[int, dict[str, Any]]:
    out = {}
    for item in raw:
        if isinstance(item, dict):
            try:
                out[int(str(item.get("ref")).strip())] = item
            except ValueError:
                continue
    return out
