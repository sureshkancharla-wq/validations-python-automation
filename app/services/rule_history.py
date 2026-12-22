"""History of every change to the rule library, so a save, a feedback round or an edit can be undone later.

Changes are recorded in the same transaction as the change itself, grouped in batches: one batch per user action
(saving generated rules, applying feedback, an import, one edit). A batch can be undone, or the library restored to
how it was before a batch, which also undoes every later batch. Undoing is recorded as a batch of its own.
"""

from __future__ import annotations

import uuid
from contextlib import contextmanager
from contextvars import ContextVar
from typing import Any, Iterator

from psycopg2.extras import Json, RealDictCursor

DDL = """
CREATE TABLE IF NOT EXISTS rule_changes (
    change_id    BIGSERIAL    PRIMARY KEY,
    batch_id     VARCHAR(12)  NOT NULL,
    project_id   VARCHAR(12)  NOT NULL,
    domain       TEXT         NOT NULL DEFAULT '',
    label        TEXT         NOT NULL DEFAULT '',
    kind         TEXT         NOT NULL,           -- create | update | strike | reactivate | delete
    rule_id      VARCHAR(12)  NOT NULL,
    before       JSONB,
    after        JSONB,
    created_at   TIMESTAMPTZ  NOT NULL DEFAULT NOW(),
    reverted_at  TIMESTAMPTZ,
    reverted_by  VARCHAR(12)
);
CREATE INDEX IF NOT EXISTS idx_rule_changes_project ON rule_changes (project_id, change_id DESC);
CREATE INDEX IF NOT EXISTS idx_rule_changes_batch ON rule_changes (batch_id);
"""

_RESTORED = ("sub_topic", "sheet_name", "rule_name", "description", "field_name", "table_name", "rule_type", "condition",
             "expected_value", "error_number", "error_message", "validation_code", "rationale", "severity", "is_active")
_current: ContextVar[dict[str, str] | None] = ContextVar("rule_batch", default=None)


@contextmanager
def batch(label: str) -> Iterator[str]:
    """Every library change inside the block belongs to one batch with this label."""
    if _current.get() is not None:          # already inside a batch: stay in it
        yield _current.get()["id"]
        return
    token = _current.set({"id": str(uuid.uuid4())[:12], "label": label})
    try:
        yield _current.get()["id"]
    finally:
        _current.reset(token)


def _plain(row: dict[str, Any] | None) -> dict[str, Any] | None:
    if row is None:
        return None
    out = {k: (v.isoformat() if hasattr(v, "isoformat") else v) for k, v in dict(row).items()}
    if "condition_expr" in out:
        out["condition"] = out.pop("condition_expr")
    return out


def record(cur: Any, kind: str, before: dict[str, Any] | None, after: dict[str, Any] | None) -> None:
    """Note one change; called by the rules service with its own cursor, inside its transaction."""
    before, after = _plain(before), _plain(after)
    if kind == "update" and before and after:
        changed = {k for k in _RESTORED if before.get(k) != after.get(k)}
        if not changed:
            return
        if changed == {"is_active"}:
            kind = "reactivate" if after["is_active"] else "strike"
    rule = after or before
    current = _current.get()
    label = current["label"] if current else {
        "create": "Rule added", "update": "Rule edited", "strike": "Rule struck off",
        "reactivate": "Rule switched on", "delete": "Rule deleted"}[kind]
    cur.execute(
        "INSERT INTO rule_changes (batch_id, project_id, domain, label, kind, rule_id, before, after) "
        "VALUES (%s, %s, %s, %s, %s, %s, %s, %s)",
        (current["id"] if current else str(uuid.uuid4())[:12], rule["project_id"], rule.get("domain") or "", label,
         kind, rule["rule_id"], Json(before) if before else None, Json(after) if after else None))


# ── Reading ────────────────────────────────────────────────────────────────
def batches(project_id: str, domain: str = "", limit: int = 200) -> list[dict[str, Any]]:
    """Newest first, with counts per kind and the rules involved."""
    from app.services.rules_service import _conn
    where, params = "project_id = %s", [project_id]
    if domain:
        where += " AND domain = %s"
        params.append(domain)
    with _conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute(
                f"SELECT batch_id, MIN(label) AS label, MIN(created_at) AS created_at, MIN(change_id) AS first_change, "
                f"COUNT(*) AS changes, COUNT(*) FILTER (WHERE reverted_at IS NOT NULL) AS reverted, "
                f"MAX(reverted_by) AS reverted_by "
                f"FROM rule_changes WHERE {where} GROUP BY batch_id ORDER BY MIN(change_id) DESC LIMIT %s",
                (*params, limit))
            rows = cur.fetchall()
            ids = [r["batch_id"] for r in rows]
            cur.execute(
                "SELECT batch_id, kind, rule_id, COALESCE(after, before) ->> 'rule_name' AS rule_name, "
                "COALESCE(after, before) ->> 'error_number' AS error_number, reverted_at IS NOT NULL AS reverted "
                "FROM rule_changes WHERE batch_id = ANY(%s) ORDER BY change_id", (ids,))
            items = cur.fetchall()
    by_batch: dict[str, list[dict[str, Any]]] = {}
    for item in items:
        by_batch.setdefault(item.pop("batch_id"), []).append(dict(item))
    out = []
    for r in rows:
        changes = by_batch.get(r["batch_id"], [])
        counts: dict[str, int] = {}
        for c in changes:
            counts[c["kind"]] = counts.get(c["kind"], 0) + 1
        out.append({"batch_id": r["batch_id"], "label": r["label"], "created_at": r["created_at"].isoformat(),
                    "changes": r["changes"], "counts": counts, "reverted": r["reverted"] == r["changes"],
                    "partly_reverted": 0 < r["reverted"] < r["changes"], "reverted_by": r["reverted_by"],
                    "rules": changes[:100]})
    return out


# ── Undoing ────────────────────────────────────────────────────────────────
class Conflict(Exception):
    """A later change touched the same rules; undo that one first (or restore to before this batch)."""


def _open_changes(cur: Any, where: str, params: tuple) -> list[dict[str, Any]]:
    cur.execute(f"SELECT * FROM rule_changes WHERE reverted_at IS NULL AND {where} ORDER BY change_id DESC", params)
    return [dict(r) for r in cur.fetchall()]


def _undo(changes: list[dict[str, Any]], label: str) -> dict[str, int]:
    """Apply the opposite of each change, newest first, as one new batch."""
    from app.services.rules_service import _conn, rules_service
    done = {"removed": 0, "restored": 0, "brought_back": 0}
    with batch(label) as undo_id:
        for change in changes:
            before = change["before"] or {}
            if change["kind"] == "create":
                done["removed"] += rules_service.delete_rule(change["rule_id"])
            elif change["kind"] == "delete":
                if not rules_service.get_rule(change["rule_id"]):
                    rules_service.create_rule({**before, "rule_id": change["rule_id"]})
                    done["brought_back"] += 1
            elif rules_service.get_rule(change["rule_id"]):
                rules_service.update_rule(change["rule_id"], {k: before[k] for k in _RESTORED if k in before})
                done["restored"] += 1
        with _conn() as conn:
            with conn.cursor() as cur:
                cur.execute("UPDATE rule_changes SET reverted_at = NOW(), reverted_by = %s WHERE change_id = ANY(%s)",
                            (undo_id, [c["change_id"] for c in changes]))
            conn.commit()
    return done


def undo_batch(project_id: str, batch_id: str) -> dict[str, int]:
    from app.services.rules_service import _conn
    with _conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            changes = _open_changes(cur, "project_id = %s AND batch_id = %s", (project_id, batch_id))
            if not changes:
                raise LookupError("Nothing to undo in this change: it was undone already or does not exist.")
            first = min(c["change_id"] for c in changes)
            cur.execute("SELECT DISTINCT label FROM rule_changes WHERE reverted_at IS NULL AND project_id = %s "
                        "AND change_id > %s AND batch_id <> %s AND rule_id = ANY(%s)",
                        (project_id, first, batch_id, list({c["rule_id"] for c in changes})))
            later = [r["label"] for r in cur.fetchall()]
    if later:
        raise Conflict(f"Later changes touched the same rules ({', '.join(later[:5])}). Undo those first, "
                       "or use “Restore to before this” to undo this change and everything after it.")
    return {**_undo(changes, f"Undo: {changes[0]['label']}"), "changes": len(changes)}


def restore_before(project_id: str, batch_id: str, domain: str = "") -> dict[str, int]:
    """The library (of the domain, when given) as it was before this batch.

    Works from states, not by replaying undos: every rule touched since then gets the state it had just before the
    first change that touched it (removed if it did not exist yet), whatever was undone in between.
    """
    from app.services.rules_service import _conn, rules_service
    with _conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("SELECT MIN(change_id) AS first, MIN(created_at) AS at FROM rule_changes "
                        "WHERE project_id = %s AND batch_id = %s", (project_id, batch_id))
            row = cur.fetchone()
            if not row or row["first"] is None:
                raise LookupError("This change is not in the history.")
            where, params = "project_id = %s AND change_id >= %s", [project_id, row["first"]]
            if domain:
                where += " AND domain = %s"
                params.append(domain)
            cur.execute(f"SELECT * FROM rule_changes WHERE {where} ORDER BY change_id", tuple(params))
            changes = [dict(r) for r in cur.fetchall()]
    open_ids = [c["change_id"] for c in changes if c["reverted_at"] is None]
    if not open_ids:
        raise LookupError("Nothing to undo: the library is already as it was then.")
    earliest: dict[str, dict[str, Any]] = {}
    for change in changes:
        earliest.setdefault(change["rule_id"], change)
    done = {"removed": 0, "restored": 0, "brought_back": 0}
    with batch(f"Restored to before {row['at']:%d %b %Y %H:%M}") as undo_id:
        for rule_id, change in earliest.items():
            before = change["before"] if change["kind"] != "create" else None
            exists = rules_service.get_rule(rule_id)
            if before is None:
                if exists:
                    done["removed"] += rules_service.delete_rule(rule_id)
            elif exists:
                restored = rules_service.update_rule(rule_id, {k: before[k] for k in _RESTORED if k in before})
                done["restored"] += restored is not None
            else:
                rules_service.create_rule({**before, "rule_id": rule_id})
                done["brought_back"] += 1
        with _conn() as conn:
            with conn.cursor() as cur:
                cur.execute("UPDATE rule_changes SET reverted_at = NOW(), reverted_by = %s WHERE change_id = ANY(%s)",
                            (undo_id, open_ids))
            conn.commit()
    return {**done, "changes": len(open_ids)}
