"""SAP Rules storage service — PostgreSQL backend via psycopg2."""

from __future__ import annotations

import logging
import uuid
from contextlib import contextmanager
from typing import Any, Generator

import psycopg2
import psycopg2.pool
from psycopg2.extras import RealDictCursor

from app.config import DATABASE_URL

logger = logging.getLogger(__name__)

# ── Schema ─────────────────────────────────────────────────────────────────

_DDL = """
CREATE TABLE IF NOT EXISTS sap_rules (
    rule_id         VARCHAR(12)  PRIMARY KEY,
    domain          VARCHAR(100) NOT NULL,
    sub_topic       VARCHAR(200) NOT NULL DEFAULT '',
    rule_name       VARCHAR(300) NOT NULL,
    description     TEXT         NOT NULL DEFAULT '',
    field_name      VARCHAR(100) NOT NULL DEFAULT '',
    table_name      VARCHAR(100) NOT NULL DEFAULT '',
    rule_type       VARCHAR(50)  NOT NULL DEFAULT 'custom',
    condition_expr  TEXT         NOT NULL DEFAULT '',
    expected_value  TEXT         NOT NULL DEFAULT '',
    error_number    VARCHAR(20)  NOT NULL DEFAULT '',
    error_message   TEXT         NOT NULL DEFAULT '',
    validation_code TEXT         NOT NULL DEFAULT '',
    rationale       TEXT         NOT NULL DEFAULT '',
    severity        VARCHAR(20)  NOT NULL DEFAULT 'medium',
    is_active       BOOLEAN      NOT NULL DEFAULT TRUE,
    source          VARCHAR(50)  NOT NULL DEFAULT 'manual',
    created_at      TIMESTAMPTZ  NOT NULL DEFAULT NOW(),
    updated_at      TIMESTAMPTZ  NOT NULL DEFAULT NOW()
);
"""

_DDL_PROJECTS = """
CREATE TABLE IF NOT EXISTS sap_projects (
    project_id   VARCHAR(12)  PRIMARY KEY,
    name         VARCHAR(200) NOT NULL UNIQUE,
    description  TEXT         NOT NULL DEFAULT '',
    created_at   TIMESTAMPTZ  NOT NULL DEFAULT NOW(),
    updated_at   TIMESTAMPTZ  NOT NULL DEFAULT NOW()
);
"""

# Existing rules (pre-projects) are moved into a "Default Project".
_MIGRATION_ADD_PROJECT_COL = """
DO $$
DECLARE default_id VARCHAR(12);
BEGIN
    IF NOT EXISTS (SELECT 1 FROM information_schema.columns WHERE table_name='sap_rules' AND column_name='project_id') THEN
        ALTER TABLE sap_rules ADD COLUMN project_id VARCHAR(12);
    END IF;
    IF NOT EXISTS (SELECT 1 FROM sap_projects) THEN
        INSERT INTO sap_projects (project_id, name, description)
        VALUES (SUBSTRING(md5(random()::text) FROM 1 FOR 12), 'Default Project', 'Auto-created for existing rules');
    END IF;
    SELECT project_id INTO default_id FROM sap_projects ORDER BY created_at ASC LIMIT 1;
    UPDATE sap_rules SET project_id = default_id WHERE project_id IS NULL;
END $$;
CREATE INDEX IF NOT EXISTS idx_sap_rules_project_domain ON sap_rules (project_id, domain);
"""

_DDL_EDA_PROFILES = """
CREATE TABLE IF NOT EXISTS eda_profiles (
    profile_id     VARCHAR(12)  PRIMARY KEY,
    project_id     VARCHAR(12)  NOT NULL,
    filename       VARCHAR(300) NOT NULL,
    file_size      BIGINT       NOT NULL DEFAULT 0,
    sheet_count    INTEGER      NOT NULL DEFAULT 0,
    total_rows     BIGINT       NOT NULL DEFAULT 0,
    total_columns  INTEGER      NOT NULL DEFAULT 0,
    profile        JSONB        NOT NULL,
    prompt         JSONB        NOT NULL,
    created_at     TIMESTAMPTZ  NOT NULL DEFAULT NOW()
);
CREATE INDEX IF NOT EXISTS idx_eda_profiles_project ON eda_profiles (project_id, created_at DESC);
"""

_DDL_EXCEL_PG = """
CREATE TABLE IF NOT EXISTS excel_pg_mappings (
    mapping_id        VARCHAR(12)  PRIMARY KEY,
    project_id        VARCHAR(12)  NOT NULL,
    name              VARCHAR(200) NOT NULL,
    source_filename   VARCHAR(300) NOT NULL DEFAULT '',
    target_schema     VARCHAR(63)  NOT NULL DEFAULT 'excel_import',
    load_mode         VARCHAR(20)  NOT NULL DEFAULT 'recreate',
    sheets            JSONB        NOT NULL DEFAULT '[]',
    last_upload_token VARCHAR(40)  NOT NULL DEFAULT '',
    created_at        TIMESTAMPTZ  NOT NULL DEFAULT NOW(),
    updated_at        TIMESTAMPTZ  NOT NULL DEFAULT NOW(),
    UNIQUE (project_id, name)
);
CREATE TABLE IF NOT EXISTS excel_pg_loads (
    load_id          VARCHAR(12)  PRIMARY KEY,
    mapping_id       VARCHAR(12),
    project_id       VARCHAR(12)  NOT NULL,
    status           VARCHAR(20)  NOT NULL,
    mode             VARCHAR(20)  NOT NULL,
    target_schema    VARCHAR(63)  NOT NULL,
    source_filename  VARCHAR(300) NOT NULL DEFAULT '',
    summary          JSONB        NOT NULL DEFAULT '{}',
    error            TEXT         NOT NULL DEFAULT '',
    created_at       TIMESTAMPTZ  NOT NULL DEFAULT NOW(),
    started_at       TIMESTAMPTZ,
    finished_at      TIMESTAMPTZ
);
CREATE INDEX IF NOT EXISTS idx_excel_pg_loads_mapping ON excel_pg_loads (mapping_id, created_at DESC);
"""

_MIGRATION_ADD_ERROR_COLS = """
DO $$
BEGIN
    IF NOT EXISTS (SELECT 1 FROM information_schema.columns WHERE table_name='sap_rules' AND column_name='error_number') THEN
        ALTER TABLE sap_rules ADD COLUMN error_number VARCHAR(20) NOT NULL DEFAULT '';
    END IF;
    IF NOT EXISTS (SELECT 1 FROM information_schema.columns WHERE table_name='sap_rules' AND column_name='error_message') THEN
        ALTER TABLE sap_rules ADD COLUMN error_message TEXT NOT NULL DEFAULT '';
    END IF;
    IF NOT EXISTS (SELECT 1 FROM information_schema.columns WHERE table_name='sap_rules' AND column_name='sheet_name') THEN
        ALTER TABLE sap_rules ADD COLUMN sheet_name VARCHAR(200) NOT NULL DEFAULT '';
    END IF;
END $$;
"""

# ── Connection pool ────────────────────────────────────────────────────────

_pool: psycopg2.pool.ThreadedConnectionPool | None = None


def _get_pool() -> psycopg2.pool.ThreadedConnectionPool:
    global _pool
    if _pool is None:
        logger.info("Creating PostgreSQL connection pool — %s", DATABASE_URL)
        _pool = psycopg2.pool.ThreadedConnectionPool(minconn=1, maxconn=10, dsn=DATABASE_URL)
        conn = _pool.getconn()
        try:
            with conn.cursor() as cur:
                cur.execute(_DDL)
                cur.execute(_DDL_PROJECTS)
                cur.execute(_MIGRATION_ADD_ERROR_COLS)
                cur.execute(_MIGRATION_ADD_PROJECT_COL)
                cur.execute(_DDL_EDA_PROFILES)
                cur.execute(_DDL_EXCEL_PG)
            conn.commit()
        finally:
            _pool.putconn(conn)
    return _pool


@contextmanager
def _conn() -> Generator:
    pool = _get_pool()
    conn = pool.getconn()
    try:
        yield conn
    except Exception:
        conn.rollback()
        raise
    finally:
        pool.putconn(conn)


# ── Row helper ─────────────────────────────────────────────────────────────

def _row(row: dict) -> dict[str, Any]:
    d = dict(row)
    for k in ("created_at", "updated_at"):
        if k in d and d[k] is not None and not isinstance(d[k], str):
            d[k] = d[k].isoformat() + ("Z" if d[k].tzinfo is None else "")
    if "condition_expr" in d:
        d["condition"] = d.pop("condition_expr")
    return d


# ── Service class ──────────────────────────────────────────────────────────

class RulesService:
    """PostgreSQL-backed SAP validation rules store."""

    # ── Projects ───────────────────────────────────────────────────────────

    def list_projects(self) -> list[dict[str, Any]]:
        sql = """
            SELECT p.*,
                   COUNT(r.rule_id)                         AS rule_count,
                   COUNT(r.rule_id) FILTER (WHERE r.is_active) AS active_count
            FROM sap_projects p
            LEFT JOIN sap_rules r ON r.project_id = p.project_id
            GROUP BY p.project_id
            ORDER BY p.created_at ASC
        """
        with _conn() as conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                cur.execute(sql)
                return [_row(r) for r in cur.fetchall()]

    def get_project(self, project_id: str) -> dict[str, Any] | None:
        with _conn() as conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                cur.execute("SELECT * FROM sap_projects WHERE project_id = %s", (project_id,))
                r = cur.fetchone()
                return _row(r) if r else None

    def get_default_project_id(self) -> str:
        with _conn() as conn:
            with conn.cursor() as cur:
                cur.execute("SELECT project_id FROM sap_projects ORDER BY created_at ASC LIMIT 1")
                r = cur.fetchone()
        if r:
            return r[0]
        return self.create_project("Default Project")["project_id"]

    def project_name_exists(self, name: str, exclude_id: str | None = None) -> bool:
        with _conn() as conn:
            with conn.cursor() as cur:
                cur.execute(
                    "SELECT 1 FROM sap_projects WHERE LOWER(name) = LOWER(%s) AND project_id <> %s",
                    (name, exclude_id or ""),
                )
                return cur.fetchone() is not None

    def create_project(self, name: str, description: str = "") -> dict[str, Any]:
        project_id = str(uuid.uuid4())[:12]
        with _conn() as conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                cur.execute(
                    "INSERT INTO sap_projects (project_id, name, description) VALUES (%s, %s, %s) RETURNING *",
                    (project_id, name, description),
                )
                result = cur.fetchone()
            conn.commit()
        return _row(result)

    def update_project(self, project_id: str, name: str | None, description: str | None) -> dict[str, Any] | None:
        sets: list[str] = ["updated_at = NOW()"]
        params: list[Any] = []
        if name is not None:
            sets.append("name = %s"); params.append(name)
        if description is not None:
            sets.append("description = %s"); params.append(description)
        params.append(project_id)
        with _conn() as conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                cur.execute(
                    f"UPDATE sap_projects SET {', '.join(sets)} WHERE project_id = %s RETURNING *", params
                )
                result = cur.fetchone()
            conn.commit()
        return _row(result) if result else None

    def delete_project(self, project_id: str) -> int:
        """Delete a project, its rules and its profiling history. Returns number of rules removed."""
        with _conn() as conn:
            with conn.cursor() as cur:
                cur.execute("DELETE FROM sap_rules WHERE project_id = %s", (project_id,))
                count = cur.rowcount
                cur.execute("DELETE FROM eda_profiles WHERE project_id = %s", (project_id,))
                cur.execute("DELETE FROM excel_pg_loads WHERE project_id = %s", (project_id,))
                cur.execute("DELETE FROM excel_pg_mappings WHERE project_id = %s", (project_id,))
                cur.execute("DELETE FROM sap_projects WHERE project_id = %s", (project_id,))
            conn.commit()
        return count

    def import_rules(
        self,
        source_project_id: str,
        target_project_id: str,
        domains: list[str] | None = None,
        rule_ids: list[str] | None = None,
        skip_duplicates: bool = True,
    ) -> dict[str, int]:
        """Copy rules from one project into another as independent new rules."""
        source_rules = self.list_rules(project_id=source_project_id)
        if domains:
            source_rules = [r for r in source_rules if r["domain"] in domains]
        if rule_ids:
            wanted = set(rule_ids)
            source_rules = [r for r in source_rules if r["rule_id"] in wanted]

        existing: set[tuple[str, str]] = set()
        if skip_duplicates:
            existing = {
                (r["domain"], r["rule_name"].strip().lower())
                for r in self.list_rules(project_id=target_project_id)
            }

        to_create: list[dict[str, Any]] = []
        skipped = 0
        for r in source_rules:
            key = (r["domain"], r["rule_name"].strip().lower())
            if skip_duplicates and key in existing:
                skipped += 1
                continue
            existing.add(key)
            copy = {k: v for k, v in r.items() if k not in ("rule_id", "created_at", "updated_at")}
            copy["project_id"] = target_project_id
            to_create.append(copy)

        self.bulk_create_rules(to_create)
        return {"imported": len(to_create), "skipped": skipped}

    # ── Rules ──────────────────────────────────────────────────────────────

    def list_rules(
        self,
        project_id: str | None = None,
        domain: str | None = None,
        sub_topic: str | None = None,
        is_active: bool | None = None,
        rule_type: str | None = None,
        severity: str | None = None,
        search: str | None = None,
    ) -> list[dict[str, Any]]:
        clauses: list[str] = []
        params: list[Any] = []
        if project_id:
            clauses.append("project_id = %s"); params.append(project_id)
        if domain:
            clauses.append("domain = %s"); params.append(domain)
        if sub_topic:
            clauses.append("LOWER(sub_topic) = LOWER(%s)"); params.append(sub_topic)
        if is_active is not None:
            clauses.append("is_active = %s"); params.append(is_active)
        if rule_type:
            clauses.append("rule_type = %s"); params.append(rule_type)
        if severity:
            clauses.append("severity = %s"); params.append(severity)
        if search:
            q = f"%{search.lower()}%"
            clauses.append(
                "(LOWER(rule_name) LIKE %s OR LOWER(description) LIKE %s"
                " OR LOWER(field_name) LIKE %s OR LOWER(table_name) LIKE %s"
                " OR LOWER(sheet_name) LIKE %s)"
            )
            params.extend([q, q, q, q, q])
        where = ("WHERE " + " AND ".join(clauses)) if clauses else ""
        with _conn() as conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                cur.execute(f"SELECT * FROM sap_rules {where} ORDER BY created_at DESC", params)
                return [_row(r) for r in cur.fetchall()]

    def get_rule(self, rule_id: str) -> dict[str, Any] | None:
        with _conn() as conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                cur.execute("SELECT * FROM sap_rules WHERE rule_id = %s", (rule_id,))
                r = cur.fetchone()
                return _row(r) if r else None

    def create_rule(self, data: dict[str, Any]) -> dict[str, Any]:
        rule_id = str(uuid.uuid4())[:12]
        sql = """
            INSERT INTO sap_rules
              (rule_id, project_id, domain, sub_topic, sheet_name, rule_name, description,
               field_name, table_name, rule_type, condition_expr,
               expected_value, error_number, error_message,
               validation_code, rationale,
               severity, is_active, source)
            VALUES
              (%(rule_id)s, %(project_id)s, %(domain)s, %(sub_topic)s, %(sheet_name)s, %(rule_name)s, %(description)s,
               %(field_name)s, %(table_name)s, %(rule_type)s, %(condition_expr)s,
               %(expected_value)s, %(error_number)s, %(error_message)s,
               %(validation_code)s, %(rationale)s,
               %(severity)s, %(is_active)s, %(source)s)
            RETURNING *
        """
        row = {
            "rule_id":         rule_id,
            "project_id":      data.get("project_id") or self.get_default_project_id(),
            "domain":          data.get("domain", ""),
            "sub_topic":       data.get("sub_topic", ""),
            "sheet_name":      str(data.get("sheet_name") or "")[:200],
            "rule_name":       data.get("rule_name", ""),
            "description":     data.get("description", ""),
            "field_name":      data.get("field_name", ""),
            "table_name":      data.get("table_name", ""),
            "rule_type":       data.get("rule_type", "custom"),
            "condition_expr":  data.get("condition", data.get("condition_expr", "")),
            "expected_value":  data.get("expected_value", ""),
            "error_number":    data.get("error_number", ""),
            "error_message":   data.get("error_message", ""),
            "validation_code": data.get("validation_code", ""),
            "rationale":       data.get("rationale", ""),
            "severity":        data.get("severity", "medium"),
            "is_active":       data.get("is_active", True),
            "source":          data.get("source", "manual"),
        }
        with _conn() as conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                cur.execute(sql, row)
                result = cur.fetchone()
            conn.commit()
        return _row(result)

    def bulk_create_rules(self, rules_data: list[dict[str, Any]]) -> list[dict[str, Any]]:
        return [self.create_rule(d) for d in rules_data]

    def update_rule(self, rule_id: str, updates: dict[str, Any]) -> dict[str, Any] | None:
        if not self.get_rule(rule_id):
            return None
        col_map = {
            "sub_topic":       "sub_topic",
            "sheet_name":      "sheet_name",
            "rule_name":       "rule_name",
            "description":     "description",
            "field_name":      "field_name",
            "table_name":      "table_name",
            "rule_type":       "rule_type",
            "condition":       "condition_expr",
            "condition_expr":  "condition_expr",
            "expected_value":  "expected_value",
            "error_number":    "error_number",
            "error_message":   "error_message",
            "validation_code": "validation_code",
            "rationale":       "rationale",
            "severity":        "severity",
            "is_active":       "is_active",
        }
        sets: list[str] = ["updated_at = NOW()"]
        params: list[Any] = []
        for key, col in col_map.items():
            if key in updates and updates[key] is not None:
                sets.append(f"{col} = %s")
                params.append(updates[key])
        params.append(rule_id)
        sql = f"UPDATE sap_rules SET {', '.join(sets)} WHERE rule_id = %s RETURNING *"
        with _conn() as conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                cur.execute(sql, params)
                result = cur.fetchone()
            conn.commit()
        return _row(result) if result else None

    def delete_rule(self, rule_id: str) -> bool:
        with _conn() as conn:
            with conn.cursor() as cur:
                cur.execute("DELETE FROM sap_rules WHERE rule_id = %s", (rule_id,))
                deleted = cur.rowcount > 0
            conn.commit()
        return deleted

    def delete_all_rules(self, project_id: str, domain: str | None = None) -> int:
        """Delete all rules of a project, optionally filtered by domain. Returns count deleted."""
        with _conn() as conn:
            with conn.cursor() as cur:
                if domain:
                    cur.execute(
                        "DELETE FROM sap_rules WHERE project_id = %s AND domain = %s", (project_id, domain)
                    )
                else:
                    cur.execute("DELETE FROM sap_rules WHERE project_id = %s", (project_id,))
                count = cur.rowcount
            conn.commit()
        return count

    def get_stats(self, project_id: str | None = None) -> dict[str, Any]:
        where = "WHERE project_id = %s" if project_id else ""
        params = (project_id,) if project_id else ()
        sql_d = f"""
            SELECT domain,
                COUNT(*)                                      AS total,
                COUNT(*) FILTER (WHERE is_active)             AS active,
                COUNT(*) FILTER (WHERE severity = 'critical') AS critical,
                COUNT(*) FILTER (WHERE severity = 'high')     AS high,
                COUNT(*) FILTER (WHERE severity = 'medium')   AS medium,
                COUNT(*) FILTER (WHERE severity = 'low')      AS low
            FROM sap_rules {where} GROUP BY domain
        """
        sql_t = (
            "SELECT COUNT(*) AS total, COUNT(*) FILTER (WHERE is_active) AS active "
            f"FROM sap_rules {where}"
        )
        with _conn() as conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                cur.execute(sql_d, params); domain_rows = cur.fetchall()
                cur.execute(sql_t, params); totals = cur.fetchone()
        domain_stats: dict[str, Any] = {}
        for r in domain_rows:
            domain_stats[r["domain"]] = {
                "total": r["total"], "active": r["active"],
                "by_severity": {k: r[k] for k in ("critical", "high", "medium", "low")},
            }
        return {
            "total_rules":  totals["total"]  if totals else 0,
            "active_rules": totals["active"] if totals else 0,
            "domains":      domain_stats,
        }


# Singleton instance used across the application
rules_service = RulesService()
