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
from app.services.precheck_core import OBJECT_KEYS, ResultBuilder, SourceWorkbook, alias_names, norm
from app.services.rule_runner import DEFAULT_KEY, run_rules
from app.services.rules_service import RulesService

_RULES_PER_TASK = 12
_SECONDS_PER_CELL = 5e-6      # whole run, measured on 32 million cells; only used to move the progress bar


class Task(NamedTuple):
    """Independent piece of work with only the columns it needs."""
    run_id: str
    frames: dict[str, pd.DataFrame]
    section: str                  # material section, or "" for rules
    rules: list[dict[str, Any]]
    records_path: str


class TaskResult(NamedTuple):
    results: list[dict[str, Any]]
    groups: list[dict[str, Any]]
    records_path: str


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


def _run_task(task: Task) -> TaskResult:
    """Evaluate one task and write its records to a CSV file ready for COPY."""
    workbook = SourceWorkbook(task.frames)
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
             folder: str, workers: int | None = None) -> Iterator[TaskResult]:
    """Yield the result of every task in report order, using several processes for large files."""
    pieces = [(name, [], set(fields)) for name, fields in SECTIONS.items()] if material else []
    # Rules on the same field share a task, so its column is prepared once
    ordered = sorted(rules, key=lambda r: (r.get("table_name") or "", r.get("field_name") or ""))
    for start in range(0, len(ordered), _RULES_PER_TASK):
        chunk = ordered[start:start + _RULES_PER_TASK]
        pieces.append(("", chunk, _rule_fields(chunk)))
    tasks = (
        Task(run_id, _only_columns(frames, fields), section, chunk, str(Path(folder) / f"{n}.csv"))
        for n, (section, chunk, fields) in enumerate(pieces)
    )
    cells = sum(df.size for df in frames.values())
    if workers is None:
        workers = worker_count(cells)

    def announce(n: int) -> None:
        section, chunk, _ = pieces[n]
        first = sum(len(c) for _, c, _ in pieces[:n]) + 1
        text = (f"Pre-checks: {section.replace('_', ' ')}" if section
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


def run(
    project_id: str, profile_id: str, frames: dict[str, pd.DataFrame],
    material: bool, sap_rules: bool, domain: str = "",
) -> dict[str, Any]:
    notes = []
    options = {"material": material, "sap_rules": sap_rules, "domain": domain, "notes": notes}
    if material and find_base_sheet(SourceWorkbook(frames)) is None:
        notes.append("Material pre-checks skipped: no sheet with a material number (MATNR) and material type (MTART) was found.")
        material = False
    rules = RulesService().list_rules(project_id=project_id, domain=domain or None, is_active=True) if sap_rules else []
    if sap_rules and not rules:
        notes.append("No active SAP rules found for this selection.")
    run_id = str(uuid.uuid4())[:12]
    with tempfile.TemporaryDirectory(prefix="prechecks_", ignore_cleanup_errors=True) as folder:
        precheck_store.save_run(run_id, project_id, profile_id, options,
                                evaluate(run_id, frames, material, rules, folder))
    return precheck_store.get_run(profile_id, project_id)
