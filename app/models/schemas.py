"""Pydantic models for file metadata and API responses."""

from __future__ import annotations

import uuid
from datetime import datetime
from typing import Any

from pydantic import BaseModel, Field


# ── File Metadata ──────────────────────────────────────────────────────────

class FileMetadata(BaseModel):
    file_id: str = Field(default_factory=lambda: str(uuid.uuid4()))
    original_filename: str
    stored_path: str
    file_size_bytes: int
    sheet_names: list[str]
    row_counts: dict[str, int]
    column_counts: dict[str, int]
    column_names: dict[str, list[str]] = {}
    uploaded_at: str = Field(default_factory=lambda: datetime.utcnow().isoformat() + "Z")


class UploadResponse(BaseModel):
    status: str = "success"
    data: FileMetadata | list[FileMetadata]


class UploadChunkCompleteRequest(BaseModel):
    upload_id: str = Field(pattern=r"^[0-9a-f]{32}$")
    filename: str
    total_chunks: int = Field(gt=0, le=100_000)


class FileListResponse(BaseModel):
    status: str = "success"
    data: list[FileMetadata]


# ── Query ──────────────────────────────────────────────────────────────────

class QueryRequest(BaseModel):
    question: str
    file_ids: list[str]
    summary: bool = False
    page: int = 1
    page_size: int = 50


class SheetStats(BaseModel):
    total: int = 0
    matched: int = 0
    mismatched: int = 0
    added: int = 0
    deleted: int = 0


class SheetResult(BaseModel):
    records: list[dict[str, Any]]
    stats: SheetStats


class PaginationInfo(BaseModel):
    page: int = 1
    page_size: int = 50
    total_pages: int = 1
    has_next: bool = False
    has_prev: bool = False


class QueryResponse(BaseModel):
    status: str = "success"
    result_id: str | None = None
    truncated: bool = False
    total_records: int = 0
    duration_seconds: float | None = None
    summary: bool = False
    pagination: PaginationInfo = PaginationInfo()
    sheets: dict[str, SheetResult] = {}
    output_file: str | None = None
    recovery: dict[str, Any] | None = None


# ── Error ──────────────────────────────────────────────────────────────────

class AttemptRecord(BaseModel):
    attempt: int
    error_type: str | None = None
    error_message: str | None = None
    fix_applied: str | None = None


class ErrorResponse(BaseModel):
    status: str = "error"
    attempts: int = 0
    history: list[AttemptRecord] = []
    root_cause: str = ""
    suggestion: str = ""


class GenericResponse(BaseModel):
    status: str
    message: str = ""
    data: Any = None


# ── SAP Rules ──────────────────────────────────────────────────────────────

class SAPRule(BaseModel):
    rule_id: str = Field(default_factory=lambda: str(uuid.uuid4())[:12])
    domain: str
    sub_topic: str = ""
    rule_name: str
    description: str
    field_name: str = ""
    table_name: str = ""
    rule_type: str = "custom"
    condition: str = ""
    expected_value: str = ""
    error_number: str = ""
    error_message: str = ""
    severity: str = "medium"
    is_active: bool = True
    source: str = "manual"  # manual | llm_generated | file_analyzed
    created_at: str = Field(default_factory=lambda: datetime.utcnow().isoformat() + "Z")
    updated_at: str = Field(default_factory=lambda: datetime.utcnow().isoformat() + "Z")


class SAPRuleCreate(BaseModel):
    project_id: str = ""
    domain: str
    sub_topic: str = ""
    sheet_name: str = ""
    rule_name: str
    description: str
    field_name: str = ""
    table_name: str = ""
    rule_type: str = "custom"
    condition: str = ""
    expected_value: str = ""
    error_number: str = ""
    error_message: str = ""
    validation_code: str = ""
    rationale: str = ""
    severity: str = "medium"


class SAPRuleUpdate(BaseModel):
    sub_topic: str | None = None
    sheet_name: str | None = None
    rule_name: str | None = None
    description: str | None = None
    field_name: str | None = None
    table_name: str | None = None
    rule_type: str | None = None
    condition: str | None = None
    expected_value: str | None = None
    error_number: str | None = None
    error_message: str | None = None
    validation_code: str | None = None
    severity: str | None = None
    is_active: bool | None = None


class GenerateRulesRequest(BaseModel):
    domain: str
    sub_topic: str = ""
    prompt: str
    count: int = Field(0, ge=0, le=300)  # 0 = as many as the data supports
    project_id: str = ""                 # rules already saved in this project are not generated again
    clarifications: list[dict[str, str]] = []  # [{question: ..., answer: ...}]
    data_profile: str = Field("", max_length=150_000)  # EDA summary from the Data Profiling tab


class ClarifyRequest(BaseModel):
    domain: str
    sub_topic: str = ""
    prompt: str
    data_profile: str = Field("", max_length=150_000)


class GenerateSingleRuleRequest(BaseModel):
    domain: str
    description: str


class FeedbackPlanRequest(BaseModel):
    project_id: str = ""
    domain: str
    text: str = Field(..., min_length=1, max_length=200_000)  # one rule per line; ~~struck~~ parts
    data_profile: str = Field("", max_length=150_000)


class FeedbackApplyRequest(BaseModel):
    project_id: str = ""
    domain: str
    actions: list[dict] = Field(..., max_length=400)


class SaveGeneratedRequest(BaseModel):
    project_id: str = ""
    domain: str
    sub_topic: str = ""
    rules: list[dict]


# ── Projects ──────────────────────────────────────────────────────────────────────

class ProjectCreate(BaseModel):
    name: str = Field(..., min_length=1, max_length=200)
    description: str = ""
    import_from_project_id: str = ""  # optional: seed the new project with a copy of another project's rules


class ProjectUpdate(BaseModel):
    name: str | None = Field(None, min_length=1, max_length=200)
    description: str | None = None


class ImportRulesRequest(BaseModel):
    source_project_id: str
    domains: list[str] = []   # empty = all domains
    rule_ids: list[str] = []  # empty = all rules (within selected domains)
    skip_duplicates: bool = True


# ── Excel → PostgreSQL ─────────────────────────────────────────────────────

class PgMappingPayload(BaseModel):
    project_id: str = ""
    name: str = Field("", max_length=200)
    source_filename: str = Field("", max_length=300)
    target_schema: str = Field("excel_import", max_length=63)
    load_mode: str = "recreate"
    upload_token: str = ""
    sheets: list[dict[str, Any]] = []


class PgLoadRequest(PgMappingPayload):
    mapping_id: str = ""
    save_mapping: bool = True
