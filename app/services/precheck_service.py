"""Runs material pre-checks and saved SAP rules on a profiled file and stores the outcome."""

from __future__ import annotations

import csv
import re
import tempfile
import uuid
from contextlib import closing
from pathlib import Path
from typing import Any, Iterator, NamedTuple

import pandas as pd

from app.services import precheck_store, progress
from app.services.material_prechecks import SECTIONS, find_base_sheet, run_material_prechecks
from app.services.parallel import parallel_map, worker_count
from app.services.precheck_core import OBJECT_KEYS, ResultBuilder, SourceWorkbook, alias_names, count_column, norm
from app.services.rule_runner import DEFAULT_KEY, RuleNotRunnable, _target_sheet, run_rules
from app.services.rules_service import RulesService

_RULES_PER_TASK = 12
_COUNT_CELLS_PER_TASK = 2_000_000   # cells per field-count task
FIELD_COUNTS = "__field_counts__"   # task section that counts filled values instead of checking
_SECONDS_PER_CELL = 5e-6      # whole run, measured on 32 million cells; only used to move the progress bar


class Task(NamedTuple):
    """Independent piece of work with only the columns it needs."""
    run_id: str
    frames: dict[str, pd.DataFrame]
    section: str                  # material section, or "" for rules
    rules: list[dict[str, Any]]
    records_path: str
    references: dict[str, pd.DataFrame] = {}   # the project's config tables, for look-ups only


class TaskResult(NamedTuple):
    results: list[dict[str, Any]]
    groups: list[dict[str, Any]]
    records_path: str
    fields: list[dict[str, Any]] = []


def _only_columns(frames: dict[str, pd.DataFrame], fields: set[str]) -> dict[str, pd.DataFrame]:
    """Frames reduced to the given fields (under any known header) plus the record keys."""
    wanted = {name for f in (*fields, *OBJECT_KEYS, "MTART") for name in alias_names(f)}
    return {
        sheet: df.loc[:, [i == 0 or norm(c) in wanted for i, c in enumerate(df.columns)]]
        for sheet, df in frames.items()
    }


def _rule_fields(rules: list[dict[str, Any]]) -> set[str]:
    fields = set(DEFAULT_KEY.values())
    for rule in rules:
        field = rule.get("field_name") or ""
        fields.add(field)
        fields.update(re.findall(r"[A-Za-z0-9_]+", f"{field} {rule.get('condition') or ''}"))
    return fields


def _count_fields(task: Task) -> TaskResult:
    fields = [{"sheet": sheet, "field": str(df.columns[i]), **count_column(df.iloc[:, i])}
              for sheet, df in task.frames.items() for i in range(df.shape[1])]
    Path(task.records_path).touch()     # no records, but every task hands over a file
    return TaskResult([], [], task.records_path, fields)


def _count_pieces(frames: dict[str, pd.DataFrame]) -> list[dict[str, pd.DataFrame]]:
    """Columns of every sheet in file order, split into pieces of about the same size."""
    pieces: list[dict[str, pd.DataFrame]] = []
    current: dict[str, pd.DataFrame] = {}
    cells = 0
    for sheet, df in frames.items():
        step = max(1, _COUNT_CELLS_PER_TASK // max(len(df), 1))
        for start in range(0, df.shape[1], step):
            part = df.iloc[:, start:start + step]
            if current and cells + part.size > _COUNT_CELLS_PER_TASK:
                pieces.append(current)
                current, cells = {}, 0
            # a sheet split across two pieces keeps its name in both
            current[sheet] = pd.concat([current[sheet], part], axis=1) if sheet in current else part
            cells += part.size
    if current:
        pieces.append(current)
    return pieces


def _run_task(task: Task) -> TaskResult:
    """Evaluate one task and write its records to a CSV file ready for COPY."""
    if task.section == FIELD_COUNTS:
        return _count_fields(task)
    workbook = SourceWorkbook(task.frames, task.references)
    out = ResultBuilder(workbook)
    if task.section:
        run_material_prechecks(workbook, out, [task.section])
    else:
        run_rules(workbook, task.rules, out)
    with open(task.records_path, "w", encoding="utf-8", errors="replace", newline="") as handle:
        # QUOTE_ALL keeps empty strings distinct from NULL
        writer = csv.writer(handle, quoting=csv.QUOTE_ALL, lineterminator="\n")
        for seq, record in enumerate(out.records):
            # PostgreSQL text cannot hold NUL characters
            writer.writerow((task.run_id, seq, *(v.replace("\x00", "") if isinstance(v, str) else v for v in record)))
    return TaskResult(out.results, out.groups, task.records_path)


def evaluate(run_id: str, frames: dict[str, pd.DataFrame], material: bool, rules: list[dict[str, Any]],
             folder: str, workers: int | None = None,
             references: dict[str, pd.DataFrame] | None = None) -> Iterator[TaskResult]:
    """Yield the result of every task in report order, using several processes for large files."""
    pieces = [(name, [], set(fields)) for name, fields in SECTIONS.items()] if material else []
    # Rules on the same field share a task, so its column is prepared once
    ordered = sorted(rules, key=lambda r: (r.get("table_name") or "", r.get("field_name") or ""))
    for start in range(0, len(ordered), _RULES_PER_TASK):
        chunk = ordered[start:start + _RULES_PER_TASK]
        pieces.append(("", chunk, _rule_fields(chunk)))
    counts = _count_pieces(frames)
    pieces += [(FIELD_COUNTS, [], set())] * len(counts)
    first_count = len(pieces) - len(counts)
    tasks = (
        Task(run_id, counts[n - first_count] if section == FIELD_COUNTS else _only_columns(frames, fields),
             section, chunk, str(Path(folder) / f"{n}.csv"), {} if section == FIELD_COUNTS else references or {})
        for n, (section, chunk, fields) in enumerate(pieces)
    )
    cells = sum(df.size for df in frames.values())
    if workers is None:
        workers = worker_count(cells)

    def announce(n: int) -> None:
        section, chunk, _ = pieces[n]
        first = sum(len(c) for _, c, _ in pieces[:n]) + 1
        text = ("Counting filled values per field" if section == FIELD_COUNTS
                else f"Pre-checks: {section.replace('_', ' ')}" if section
                else f"SAP rules {first}-{first + len(chunk) - 1} of {len(rules)}")
        progress.report(n / len(pieces), f"{text} (step {n + 1} of {len(pieces)})", (n + 1) / len(pieces),
                        cells * _SECONDS_PER_CELL / len(pieces))

    if pieces:
        announce(0)
    with closing(parallel_map(_run_task, tasks, workers)) as results:
        for n, result in enumerate(results, start=1):
            yield result              # the caller stores it before asking for the next one
            if n < len(pieces):
                announce(n)


RULE_STATUS = {"active": "switched on", "inactive": "switched off", "all": "all"}


def _rule_sheet(workbook: SourceWorkbook, rule: dict[str, Any]) -> str | None:
    """Sheet of the file a rule checks, or None when the file has no sheet for it."""
    try:
        return _target_sheet(workbook, rule)
    except RuleNotRunnable:
        return None


def run(
    project_id: str, profile_id: str, frames: dict[str, pd.DataFrame],
    material: bool, sap_rules: bool, domain: str = "", references: dict[str, pd.DataFrame] | None = None,
    sheets: list[str] | None = None, rule_status: str = "active",
) -> dict[str, Any]:
    """Run the checks. `sheets` limits the checking to those sheets of the file (the others stay available for
    look-ups); `rule_status` picks switched-on ("active"), switched-off ("inactive") or all saved rules."""
    notes = []
    references = references or {}
    rule_status = rule_status if rule_status in RULE_STATUS else "active"
    whole = SourceWorkbook(frames)
    used = [name for name in references if whole.find_sheet(name) is None]
    chosen = [s for s in frames if s in set(sheets or [])] if sheets else list(frames)
    if sheets and not chosen:
        raise ValueError("None of the selected sheets is in this file.")
    options = {"material": material, "sap_rules": sap_rules, "domain": domain, "notes": notes, "config_tables": used,
               "sheets": chosen if len(chosen) < len(frames) else [], "rule_status": rule_status}
    if used:
        notes.append(f"Config tables used for look-ups: {', '.join(f'{n} ({len(references[n]):,} rows)' for n in used)}.")
    checked = {s: frames[s] for s in chosen}
    if len(chosen) < len(frames):
        others = [s for s in frames if s not in checked]
        notes.append(f"Checked {len(chosen)} of {len(frames)} sheets: {', '.join(chosen)}. "
                     f"The other sheets were only used for look-ups.")
        references = {**references, **{s: frames[s] for s in others}}   # a file sheet wins over a config table
    if material and find_base_sheet(SourceWorkbook(checked)) is None:
        notes.append("Material pre-checks skipped: no selected sheet has a material number (MATNR) and material type (MTART)."
                     if len(chosen) < len(frames) else
                     "Material pre-checks skipped: no sheet with a material number (MATNR) and material type (MTART) was found.")
        material = False
    rules = RulesService().list_rules(project_id=project_id, domain=domain or None) if sap_rules else []
    off = sum(not r.get("is_active", True) for r in rules)
    if rule_status == "active":
        rules = [r for r in rules if r.get("is_active", True)]
        if off:
            notes.append(f"{off} SAP rule{'s' if off != 1 else ''} switched off (struck through) in SAP Rules "
                         f"{'were' if off != 1 else 'was'} not run.")
    elif rule_status == "inactive":
        rules = [r for r in rules if not r.get("is_active", True)]
        if rules:
            notes.append(f"Only the {len(rules)} switched-off (struck through) SAP rule{'s were' if len(rules) != 1 else ' was'} run.")
    elif off:
        notes.append(f"All saved SAP rules were run, including {off} switched off (struck through).")
    if len(chosen) < len(frames) and rules:
        keep = [r for r in rules if _rule_sheet(whole, r) in checked]
        if len(keep) < len(rules):
            left = len(rules) - len(keep)
            notes.append(f"{left} SAP rule{'s' if left != 1 else ''} on other sheets (or on no sheet of this file) "
                         f"{'were' if left != 1 else 'was'} not run.")
        rules = keep
    if sap_rules and not rules:
        kind = "" if rule_status == "all" else RULE_STATUS[rule_status] + " "
        notes.append(f"No {kind}SAP rules found for this selection.")
    frames = checked
    run_id = str(uuid.uuid4())[:12]
    with tempfile.TemporaryDirectory(prefix="prechecks_", ignore_cleanup_errors=True) as folder:
        precheck_store.save_run(run_id, project_id, profile_id, options,
                                evaluate(run_id, frames, material, rules, folder, references=references))
    return precheck_store.get_run(profile_id, project_id)
