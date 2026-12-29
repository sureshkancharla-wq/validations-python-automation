"""Data trackers in the database. Every save is a new version (the last ones are kept), so a change of the
assistant or of the user can be undone. A save names the version it started from: when the tracker changed in
between (another tab, another user), the save is refused instead of overwriting that change."""

from __future__ import annotations

import copy
import threading
from contextlib import contextmanager
from datetime import datetime, timezone
from typing import Any

KEEP_VERSIONS = 30


class Conflict(Exception):
    """The tracker changed since the version the save started from."""


def _summary(doc: dict[str, Any], updated: Any) -> dict[str, Any]:
    return {"id": doc["id"], "name": doc["name"], "project_id": doc.get("project_id", ""),
            "sheets": [s["name"] for s in doc.get("sheets") or []],
            "rows": sum(len(s.get("rows") or []) for s in doc.get("sheets") or []),
            "open_questions": sum(1 for q in doc.get("questions") or [] if q.get("status") == "open"),
            "version": doc.get("version", 0), "updated": updated}


class DbStore:
    _DDL = """
    CREATE TABLE IF NOT EXISTS data_trackers (
        tracker_id  VARCHAR(12) PRIMARY KEY,
        project_id  VARCHAR(12) NOT NULL DEFAULT '',
        name        TEXT        NOT NULL,
        version     INTEGER     NOT NULL,
        doc         JSONB       NOT NULL,
        created_at  TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        updated_at  TIMESTAMPTZ NOT NULL DEFAULT NOW()
    );
    CREATE INDEX IF NOT EXISTS data_trackers_project ON data_trackers (project_id, updated_at DESC);
    CREATE TABLE IF NOT EXISTS data_tracker_versions (
        tracker_id  VARCHAR(12) NOT NULL,
        version     INTEGER     NOT NULL,
        note        TEXT        NOT NULL DEFAULT '',
        doc         JSONB       NOT NULL,
        created_at  TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        PRIMARY KEY (tracker_id, version)
    );
    """

    def __init__(self) -> None:
        self._ready = False

    @contextmanager
    def _cursor(self):
        from psycopg2.extras import RealDictCursor
        from app.services.rules_service import _conn

        with _conn() as conn, conn.cursor(cursor_factory=RealDictCursor) as cur:
            if not self._ready:
                cur.execute(self._DDL)
                conn.commit()
                self._ready = True
            yield cur
            conn.commit()

    def list(self, project_id: str) -> list[dict[str, Any]]:
        with self._cursor() as cur:
            cur.execute("SELECT doc, updated_at FROM data_trackers WHERE project_id = %s ORDER BY updated_at DESC",
                        (project_id or "",))
            return [_summary(r["doc"], r["updated_at"].isoformat()) for r in cur.fetchall()]

    def get(self, tracker_id: str) -> dict[str, Any] | None:
        with self._cursor() as cur:
            cur.execute("SELECT doc FROM data_trackers WHERE tracker_id = %s", (tracker_id,))
            row = cur.fetchone()
            return row["doc"] if row else None

    def save(self, doc: dict[str, Any], note: str, base_version: int | None = None) -> dict[str, Any]:
        from psycopg2.extras import Json
        with self._cursor() as cur:
            cur.execute("SELECT version FROM data_trackers WHERE tracker_id = %s FOR UPDATE", (doc["id"],))
            row = cur.fetchone()
            current = row["version"] if row else 0
            if base_version is not None and row and base_version != current:
                raise Conflict(f"the tracker is at version {current}, not {base_version}")
            doc = {**doc, "version": current + 1}
            cur.execute(
                "INSERT INTO data_trackers (tracker_id, project_id, name, version, doc) VALUES (%s,%s,%s,%s,%s) "
                "ON CONFLICT (tracker_id) DO UPDATE SET name = EXCLUDED.name, version = EXCLUDED.version, "
                "doc = EXCLUDED.doc, updated_at = NOW()",
                (doc["id"], doc.get("project_id") or "", doc["name"], doc["version"], Json(doc)))
            cur.execute("INSERT INTO data_tracker_versions (tracker_id, version, note, doc) VALUES (%s,%s,%s,%s)",
                        (doc["id"], doc["version"], note[:500], Json(doc)))
            cur.execute("DELETE FROM data_tracker_versions WHERE tracker_id = %s AND version <= %s",
                        (doc["id"], doc["version"] - KEEP_VERSIONS))
        return doc

    def versions(self, tracker_id: str) -> list[dict[str, Any]]:
        with self._cursor() as cur:
            cur.execute("SELECT version, note, created_at FROM data_tracker_versions WHERE tracker_id = %s "
                        "ORDER BY version DESC", (tracker_id,))
            return [{"version": r["version"], "note": r["note"], "at": r["created_at"].isoformat()}
                    for r in cur.fetchall()]

    def version(self, tracker_id: str, version: int) -> dict[str, Any] | None:
        with self._cursor() as cur:
            cur.execute("SELECT doc FROM data_tracker_versions WHERE tracker_id = %s AND version = %s",
                        (tracker_id, version))
            row = cur.fetchone()
            return row["doc"] if row else None

    def delete(self, tracker_id: str) -> None:
        with self._cursor() as cur:
            cur.execute("DELETE FROM data_tracker_versions WHERE tracker_id = %s", (tracker_id,))
            cur.execute("DELETE FROM data_trackers WHERE tracker_id = %s", (tracker_id,))


class MemoryStore:
    """The same, in memory (tests)."""

    def __init__(self) -> None:
        self.docs: dict[str, tuple[dict[str, Any], str]] = {}
        self.history: dict[str, list[tuple[int, str, dict[str, Any], str]]] = {}
        self.lock = threading.Lock()

    def list(self, project_id: str) -> list[dict[str, Any]]:
        items = [(d, at) for d, at in self.docs.values() if d.get("project_id", "") == (project_id or "")]
        return [_summary(d, at) for d, at in sorted(items, key=lambda x: x[1], reverse=True)]

    def get(self, tracker_id: str) -> dict[str, Any] | None:
        hit = self.docs.get(tracker_id)
        return copy.deepcopy(hit[0]) if hit else None

    def save(self, doc: dict[str, Any], note: str, base_version: int | None = None) -> dict[str, Any]:
        with self.lock:
            current = self.docs[doc["id"]][0]["version"] if doc["id"] in self.docs else 0
            if base_version is not None and doc["id"] in self.docs and base_version != current:
                raise Conflict(f"the tracker is at version {current}, not {base_version}")
            doc = copy.deepcopy({**doc, "version": current + 1})
            at = datetime.now(timezone.utc).isoformat()
            self.docs[doc["id"]] = (doc, at)
            h = self.history.setdefault(doc["id"], [])
            h.append((doc["version"], note, copy.deepcopy(doc), at))
            del h[:-KEEP_VERSIONS]
            return copy.deepcopy(doc)

    def versions(self, tracker_id: str) -> list[dict[str, Any]]:
        return [{"version": v, "note": n, "at": at} for v, n, _d, at in reversed(self.history.get(tracker_id, []))]

    def version(self, tracker_id: str, version: int) -> dict[str, Any] | None:
        hit = next((d for v, _n, d, _at in self.history.get(tracker_id, []) if v == version), None)
        return copy.deepcopy(hit) if hit else None

    def delete(self, tracker_id: str) -> None:
        self.docs.pop(tracker_id, None)
        self.history.pop(tracker_id, None)


store: DbStore | MemoryStore = DbStore()
