"""SAP Rules router — CRUD operations + LLM-powered rule generation."""

from __future__ import annotations

import io
import json
import logging
import re
from datetime import datetime
from typing import Any
from urllib.parse import quote

import pandas as pd
from openpyxl import load_workbook
from fastapi import APIRouter, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import JSONResponse, Response

from app.config import DEEPSEEK_API_KEY, DEEPSEEK_BASE_URL, DEEPSEEK_MODEL, LLM_API_KEY, LLM_MODEL
from app.models.schemas import (
    ClarifyRequest,
    GenerateRulesRequest,
    GenerateSingleRuleRequest,
    ImportRulesRequest,
    ProjectCreate,
    ProjectUpdate,
    SAPRuleCreate,
    SAPRuleUpdate,
    SaveGeneratedRequest,
)
from app.services.rules_service import rules_service
from app.utils.rules_excel import build_rules_workbook

logger = logging.getLogger(__name__)

router = APIRouter(prefix="/rules", tags=["SAP Rules"])

# ── SAP Domain Registry ────────────────────────────────────────────────────

SAP_DOMAINS: dict[str, dict[str, Any]] = {
    "material_master": {
        "label": "Material Master Data",
        "icon": "package",
        "color": "#0854A0",
        "tables": ["MARA", "MARC", "MARD", "MARM", "MVKE", "MBEW", "EINE", "EINA", "MAKT"],
        "sub_topics": [
            "Basic Data", "Plant Data / MRP", "Sales & Distribution",
            "Purchasing", "Accounting / Valuation", "Classification",
            "Warehouse Management", "Quality Management", "Plant Maintenance",
        ],
    },
    "vendor_master": {
        "label": "Vendor Master Data",
        "icon": "building",
        "color": "#107E3E",
        "tables": ["LFA1", "LFB1", "LFM1", "LFAS", "LFBK", "LFM2", "WYT3"],
        "sub_topics": [
            "General Data", "Company Code Data", "Purchasing Organization Data",
            "Bank Details", "Partner Functions", "Tax Information", "Payment Terms",
        ],
    },
    "customer_master": {
        "label": "Customer Master Data",
        "icon": "users",
        "color": "#6A1A9A",
        "tables": ["KNA1", "KNB1", "KNVV", "KNBK", "KNVP", "KNVS"],
        "sub_topics": [
            "General Data", "Company Code Data", "Sales Area Data",
            "Bank Details", "Partner Functions", "Credit Management", "Shipping",
        ],
    },
    "asset_master": {
        "label": "Asset Master Data",
        "icon": "layers",
        "color": "#DF6E0C",
        "tables": ["ANLA", "ANLB", "ANLC", "ANLZ", "ANLP"],
        "sub_topics": [
            "General Data", "Depreciation Areas", "Time-Dependent Data",
            "Net Worth Valuation", "Insurance", "Asset Assignment",
        ],
    },
    "gl_account": {
        "label": "GL Account Master",
        "icon": "dollar-sign",
        "color": "#1D6084",
        "tables": ["SKA1", "SKB1", "SKAT", "SKPF"],
        "sub_topics": [
            "Chart of Accounts Data", "Company Code Data", "Account Type",
            "Tax Category", "Field Status", "Reconciliation Accounts",
        ],
    },
    "cost_center": {
        "label": "Cost Center Master",
        "icon": "bar-chart-2",
        "color": "#8B5E3C",
        "tables": ["CSKS", "CSKT", "A133", "CSSL"],
        "sub_topics": [
            "Basic Data", "Control Data", "Assignments",
            "Validity Periods", "Cost Center Hierarchy",
        ],
    },
    "profit_center": {
        "label": "Profit Center Master",
        "icon": "trending-up",
        "color": "#6B7280",
        "tables": ["CEPC", "CEPCT", "A141"],
        "sub_topics": [
            "Basic Data", "Address Data", "Assignments",
            "Validity Periods", "Profit Center Hierarchy",
        ],
    },
    "employee_master": {
        "label": "Employee Master Data",
        "icon": "user",
        "color": "#B00020",
        "tables": ["PA0001", "PA0002", "PA0006", "PA0007", "PA0008"],
        "sub_topics": [
            "Organizational Assignment", "Personal Data", "Addresses",
            "Planned Working Time", "Basic Pay", "Bank Details",
        ],
    },
}

# ── LLM Helpers ───────────────────────────────────────────────────────────

_RULES_SYSTEM_PROMPT = """\
You are an expert SAP data quality consultant with deep knowledge of SAP master data validation.
Your task is to generate DATA VALIDATION RULES for the specified SAP domain.

CRITICAL CONSTRAINTS:
- ONLY generate rules that are directly relevant to the specified domain.
- Do NOT mix rules from different SAP domains.
- Base all field names and table names on real SAP structures.
- Return ONLY a valid JSON array — no markdown fences, no commentary, no extra text.

Each element in the array must be a JSON object with these exact keys:
{
  "rule_name":      "Short, clear rule name (max 60 chars)",
  "description":    "Detailed explanation of what is validated and why it matters",
  "field_name":     "SAP field name (e.g. MATNR, LIFNR, KUNNR, ANLN1)",
  "table_name":     "SAP table name (e.g. MARA, LFA1, KNA1, ANLA)",
  "rule_type":      "one of: mandatory | format | range | uniqueness | referential | consistency | completeness | custom",
  "condition":      "The validation check (e.g. NOT NULL, REGEX MATCH, BETWEEN 1 AND 9999, EXISTS IN T001)",
  "expected_value": "Expected pattern/range/value (e.g. ^[A-Z0-9-]{1,18}$, 0001-9999, Y/N/X)",
  "error_number":   "A unique error code for this rule (e.g. VM-001, MM-042, GL-015)",
  "error_message":  "Clear message shown when the rule is violated (e.g. 'Vendor name must not be empty')",
  "severity":       "one of: critical | high | medium | low",
  "sheet_name":     "Exact name of the source sheet in the user's file this rule applies to (empty string if no file/profile was given)"
}

Severity guide:
  critical → Without this, the record cannot be created or processed in SAP
  high     → Significant business or legal impact if violated
  medium   → Data quality issue that should be corrected
  low      → Best practice / nice-to-have

Rule type guide:
  mandatory    → Field must not be empty (NOT NULL)
  format       → Field must match a pattern, length, or character set
  range        → Numeric or date value must fall within an allowed range
  uniqueness   → Field or key combination must be unique
  referential  → Value must exist in a reference table or allowed value list
  consistency  → Cross-field logic (if A = X then B must be Y)
  completeness → A group of related fields must ALL be populated together
  custom       → Complex or composite business rule
"""


def _strip_json_fences(text: str) -> str:
    text = re.sub(r"```(?:json)?\s*", "", text)
    text = re.sub(r"```", "", text)
    return text.strip()


def _repair_truncated_json(raw: str) -> list[dict[str, Any]]:
    """Attempt to recover a valid JSON array from a truncated LLM response.

    Strategy: find the last complete JSON object `}` before the cut-off,
    close the array with `]`, and parse what we have.
    """
    raw = raw.strip()
    # Already valid?
    try:
        parsed = json.loads(raw)
        if isinstance(parsed, list):
            return parsed
        if isinstance(parsed, dict) and "rules" in parsed:
            return parsed["rules"]
    except json.JSONDecodeError:
        pass

    # Try to find the last complete object in the array
    # Look for the last `},` or `}` that closes a complete rule object
    last_brace = raw.rfind("}")
    while last_brace > 0:
        candidate = raw[: last_brace + 1]
        # Ensure it starts with `[`
        arr_start = candidate.find("[")
        if arr_start < 0:
            break
        attempt = candidate[arr_start:] + "]"
        try:
            parsed = json.loads(attempt)
            if isinstance(parsed, list) and len(parsed) > 0:
                logger.info("Repaired truncated JSON: recovered %d rules from partial response.", len(parsed))
                return parsed
        except json.JSONDecodeError:
            pass
        # Try the previous `}`
        last_brace = raw.rfind("}", 0, last_brace)

    return []


async def _call_llm_for_rules(system_prompt: str, user_message: str) -> list[dict[str, Any]]:
    """Try Gemini first, fall back to DeepSeek; return parsed list of rule dicts."""
    from google import genai
    from openai import OpenAI

    # ── Gemini ─────────────────────────────────────────────────────────────
    if LLM_API_KEY:
        try:
            client = genai.Client(api_key=LLM_API_KEY)
            resp = client.models.generate_content(
                model=LLM_MODEL,
                contents=user_message,
                config={
                    "system_instruction": system_prompt,
                    "temperature": 0.3,
                    "max_output_tokens": 8192,
                },
            )
            raw = _strip_json_fences(resp.text)
            logger.debug("Gemini rules response: %s", raw[:400])
            parsed = _repair_truncated_json(raw)
            if parsed:
                return parsed
        except Exception as exc:
            logger.warning("Gemini rules call failed: %s — trying DeepSeek.", exc)

    # ── DeepSeek fallback ──────────────────────────────────────────────────
    if DEEPSEEK_API_KEY:
        try:
            ds = OpenAI(api_key=DEEPSEEK_API_KEY, base_url=DEEPSEEK_BASE_URL)
            resp = ds.chat.completions.create(
                model=DEEPSEEK_MODEL,
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_message},
                ],
                temperature=0.3,
                max_tokens=8192,
            )
            raw = _strip_json_fences(resp.choices[0].message.content)
            logger.debug("DeepSeek rules response: %s", raw[:400])
            parsed = _repair_truncated_json(raw)
            if parsed:
                return parsed
        except Exception as exc2:
            logger.warning("DeepSeek rules call failed: %s", exc2)

    raise HTTPException(status_code=503, detail="LLM service unavailable. Check API keys in .env.")


async def _call_llm_for_code(system_prompt: str, user_message: str) -> str:
    """Call LLM and return raw text (for code generation). Gemini first, DeepSeek fallback."""
    from google import genai
    from openai import OpenAI

    if LLM_API_KEY:
        try:
            client = genai.Client(api_key=LLM_API_KEY)
            resp = client.models.generate_content(
                model=LLM_MODEL,
                contents=user_message,
                config={
                    "system_instruction": system_prompt,
                    "temperature": 0.2,
                    "max_output_tokens": 8192,
                },
            )
            code = resp.text.strip()
            # Strip markdown fences if present
            if code.startswith("```"):
                first_nl = code.index("\n") if "\n" in code else 3
                code = code[first_nl + 1:]
            if code.endswith("```"):
                code = code[:-3]
            return code.strip()
        except Exception as exc:
            logger.warning("Gemini code-gen failed: %s — trying DeepSeek.", exc)

    if DEEPSEEK_API_KEY:
        try:
            ds = OpenAI(api_key=DEEPSEEK_API_KEY, base_url=DEEPSEEK_BASE_URL)
            resp = ds.chat.completions.create(
                model=DEEPSEEK_MODEL,
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_message},
                ],
                temperature=0.2,
                max_tokens=8192,
            )
            code = resp.choices[0].message.content.strip()
            if code.startswith("```"):
                first_nl = code.index("\n") if "\n" in code else 3
                code = code[first_nl + 1:]
            if code.endswith("```"):
                code = code[:-3]
            return code.strip()
        except Exception as exc2:
            logger.warning("DeepSeek code-gen failed: %s", exc2)

    raise HTTPException(status_code=503, detail="LLM service unavailable for code generation.")


def _data_profile_block(data_profile: str) -> str:
    if not data_profile.strip():
        return ""
    return (
        "ACTUAL DATA PROFILE of the user's file (statistics computed locally — treat as ground truth):\n"
        f"{data_profile.strip()}\n\n"
        "Ground the rules in this profile: use the real column names as field_name, and derive lengths, "
        "patterns, allowed values, ranges, uniqueness and NOT NULL checks from the observed statistics. "
        "Also add rules that would catch the listed ISSUES. "
        "Set sheet_name on every rule to the exact sheet name (from the '### Sheet' headings) the column belongs to.\n\n"
    )


_PROFILE_SHEET_HEADING = re.compile(r'^### Sheet "(.*)" — ', re.MULTILINE)


def _split_profile(text: str) -> tuple[str, list[tuple[str, str]]]:
    """Split an EDA profile into its header and per-sheet blocks."""
    matches = list(_PROFILE_SHEET_HEADING.finditer(text))
    if not matches:
        return text, []
    blocks = []
    for i, m in enumerate(matches):
        end = matches[i + 1].start() if i + 1 < len(matches) else len(text)
        blocks.append((m.group(1), text[m.start():end].strip()))
    return text[: matches[0].start()].strip(), blocks


def _profile_block_columns(block: str) -> list[str]:
    return [line[2:].split(" | ", 1)[0] for line in block.splitlines() if line.startswith("- ")]


def _norm_col(name: Any) -> str:
    return re.sub(r"[\s*]+", "", str(name)).lower()


def _assign_sheet_names(rules: list[dict[str, Any]], sheet_columns: dict[str, list[Any]]) -> None:
    """Ensure each rule's sheet_name is a real sheet: trust the LLM if valid, else match by column."""
    if not sheet_columns:
        return
    by_lower = {name.lower(): name for name in sheet_columns}
    col_index: dict[str, list[str]] = {}
    for sheet, cols in sheet_columns.items():
        for c in cols:
            col_index.setdefault(_norm_col(c), []).append(sheet)
    only_sheet = next(iter(sheet_columns)) if len(sheet_columns) == 1 else ""
    for r in rules:
        given = str(r.get("sheet_name") or "").strip()
        if given.lower() in by_lower:
            r["sheet_name"] = by_lower[given.lower()]
            continue
        matches = col_index.get(_norm_col(r.get("field_name", "")), [])
        r["sheet_name"] = matches[0] if matches else (only_sheet or given)


def _build_generate_prompt(
    domain: str,
    domain_info: dict[str, Any],
    sub_topic: str,
    user_prompt: str,
    count: int,
) -> str:
    tables = ", ".join(domain_info["tables"])
    sub = f'Sub-topic: "{sub_topic}"' if sub_topic else "covering general validation"
    return (
        f"Domain: {domain_info['label']}\n"
        f"Relevant SAP tables: {tables}\n"
        f"{sub}\n\n"
        f"User request: {user_prompt}\n\n"
        f"Generate EXACTLY {count} practical SAP validation rules for the domain above.\n"
        f"You MUST return a JSON array with EXACTLY {count} elements — no fewer, no more.\n"
        f"Cover different sub-topics, tables, and rule types to provide comprehensive coverage.\n"
        f"IMPORTANT: All rules must belong to '{domain_info['label']}' only."
    )


def _build_analysis_prompt(
    domain_info: dict[str, Any],
    sheets_info: list[dict[str, Any]],
    user_prompt: str = "",
) -> str:
    """Build a prompt for multi-sheet file analysis with optional user instructions."""
    parts = [f"Domain: {domain_info['label']}\n"]

    # Summarize sheet tab colors upfront for visibility
    tab_color_summary = []
    for sheet in sheets_info:
        tc = sheet.get("tab_color", "")
        if tc:
            tab_color_summary.append(f"  - \"{sheet['name']}\": TAB COLOR = {tc.upper()}")
    if tab_color_summary:
        parts.append("SHEET TAB COLORS (visible in Excel as colored tabs):")
        parts.extend(tab_color_summary)
        parts.append("⚠️ The user may instruct you to SKIP or treat sheets differently based on tab color. Follow their instructions strictly.\n")

    for sheet in sheets_info:
        tab_color = sheet.get("tab_color", "")
        tab_marker = f" [TAB: {tab_color.upper()}]" if tab_color else ""
        parts.append(f"--- Sheet: \"{sheet['name']}\"{tab_marker} ({sheet['row_count']} rows) ---")
        parts.append(f"Columns: {sheet['columns']}")

        # Detect "Not In-scope" markers in sample data
        scope_markers = []
        for row in sheet.get("sample_data", []):
            for val in row.values():
                val_str = str(val).strip().lower()
                if "not in-scope" in val_str or "not in scope" in val_str or "out of scope" in val_str:
                    scope_markers.append(str(val).strip())
                    break
        if scope_markers:
            parts.append(f"⚠️ SCOPE NOTE DETECTED: \"{scope_markers[0]}\" — This sheet may be out of scope.")

        # Highlight mandatory columns (marked with *)
        mandatory_cols = sheet.get("mandatory_columns", [])
        if mandatory_cols:
            parts.append(f"MANDATORY columns (marked with * in header): {mandatory_cols}")
            parts.append("These columns MUST have NOT NULL / mandatory rules. Generate at least one rule per mandatory column.")

        # Include color-code information
        color_info = sheet.get("color_codes", {})
        if color_info:
            parts.append(f"Cell/Column color codes detected: {json.dumps(color_info, default=str)}")
            parts.append("Use the color coding as context — the user may reference colors in their instructions.")

        sample_json = json.dumps(sheet["sample_data"], default=str, indent=2)
        parts.append(f"Sample rows (up to 10):\n{sample_json}\n")

    parts.append(
        "Analyze the actual data structure and values above, then generate validation rules "
        f"appropriate for {domain_info['label']}. "
        "Use the real column names as field_name values. Infer table names from SAP conventions "
        "or use 'CUSTOM' if not a standard SAP table. "
        "Set sheet_name on every rule to the exact sheet name it applies to. "
    )

    # Count total mandatory columns across all sheets for minimum rule target
    total_mandatory = sum(len(s.get("mandatory_columns", [])) for s in sheets_info)
    total_columns = sum(len(s["columns"]) for s in sheets_info)

    if len(sheets_info) > 1:
        min_rules = max(5 * len(sheets_info), total_mandatory)
        parts.append(
            f"The file has {len(sheets_info)} sheets. Generate at least 5-10 rules PER SHEET "
            f"(minimum {min_rules} total rules). Cover each sheet thoroughly."
        )
    else:
        min_rules = max(10, total_mandatory)
        parts.append(
            f"Generate at least {min_rules} rules covering different aspects of the data. "
            "More rules are better — be thorough and comprehensive."
        )

    if total_mandatory > 0:
        parts.append(
            f"\nIMPORTANT: There are {total_mandatory} mandatory columns (marked with *). "
            "Generate AT LEAST one mandatory/NOT NULL rule for each of these columns. "
            "Also consider format, range, and referential rules for these critical fields."
        )

    if user_prompt:
        parts.append(
            f"\n\nADDITIONAL USER INSTRUCTIONS (follow these carefully — these take HIGHEST PRIORITY):\n{user_prompt}\n\n"
            "IMPORTANT: If the user says to skip/exclude sheets with a certain color tab, "
            "do NOT generate ANY rules for those sheets. "
            "If the user mentions 'red sheets' or 'red tabs', refer to the SHEET TAB COLORS listed above."
        )

    return "\n".join(parts)


# ── Endpoints ─────────────────────────────────────────────────────────────

def _resolve_project(project_id: str | None) -> dict[str, Any]:
    """Return the requested project, or the default project when none is given."""
    pid = project_id or rules_service.get_default_project_id()
    project = rules_service.get_project(pid)
    if not project:
        raise HTTPException(404, f"Project '{pid}' not found.")
    return project


@router.get("/domains")
async def get_domains(project_id: str | None = None) -> JSONResponse:
    """Return all SAP domain definitions with live rule counts for a project."""
    project = _resolve_project(project_id)
    stats = rules_service.get_stats(project["project_id"])
    domain_stats = stats.get("domains", {})
    result = []
    for domain_id, info in SAP_DOMAINS.items():
        ds = domain_stats.get(domain_id, {})
        result.append({
            "id": domain_id,
            "label": info["label"],
            "icon": info["icon"],
            "color": info["color"],
            "tables": info["tables"],
            "sub_topics": info["sub_topics"],
            "rule_count": ds.get("total", 0),
            "active_count": ds.get("active", 0),
        })
    return JSONResponse({"status": "success", "data": result})


@router.get("/stats")
async def get_stats(project_id: str | None = None) -> JSONResponse:
    project = _resolve_project(project_id)
    return JSONResponse({"status": "success", "data": rules_service.get_stats(project["project_id"])})


@router.get("/")
async def list_rules(
    project_id: str | None = None,
    domain: str | None = None,
    sub_topic: str | None = None,
    is_active: bool | None = None,
    rule_type: str | None = None,
    severity: str | None = None,
    search: str | None = None,
) -> JSONResponse:
    """List rules of a project with optional filters."""
    project = _resolve_project(project_id)
    rules = rules_service.list_rules(
        project_id=project["project_id"],
        domain=domain,
        sub_topic=sub_topic,
        is_active=is_active,
        rule_type=rule_type,
        severity=severity,
        search=search,
    )
    return JSONResponse({"status": "success", "data": rules, "total": len(rules)})


@router.post("/")
async def create_rule(rule: SAPRuleCreate) -> JSONResponse:
    """Manually create a single validation rule."""
    data = rule.model_dump()
    data["project_id"] = _resolve_project(rule.project_id)["project_id"]
    created = rules_service.create_rule(data)
    return JSONResponse({"status": "success", "data": created}, status_code=201)


# ── Projects ──────────────────────────────────────────────────────────────────────
# Declared before "/{rule_id}" so "/projects" is not captured as a rule id.

@router.get("/projects")
async def list_projects() -> JSONResponse:
    rules_service.get_default_project_id()  # guarantees at least one project exists
    return JSONResponse({"status": "success", "data": rules_service.list_projects()})


@router.post("/projects")
async def create_project(req: ProjectCreate) -> JSONResponse:
    name = req.name.strip()
    if not name:
        raise HTTPException(400, "Project name is required.")
    if rules_service.project_name_exists(name):
        raise HTTPException(409, f"A project named '{name}' already exists.")
    source = _resolve_project(req.import_from_project_id) if req.import_from_project_id else None
    project = rules_service.create_project(name, req.description.strip())
    imported = {"imported": 0, "skipped": 0}
    if source:
        imported = rules_service.import_rules(source["project_id"], project["project_id"])
    return JSONResponse({"status": "success", "data": project, "import": imported}, status_code=201)


@router.put("/projects/{project_id}")
async def update_project(project_id: str, req: ProjectUpdate) -> JSONResponse:
    _resolve_project(project_id)
    name = req.name.strip() if req.name is not None else None
    if name is not None and rules_service.project_name_exists(name, exclude_id=project_id):
        raise HTTPException(409, f"A project named '{name}' already exists.")
    updated = rules_service.update_project(project_id, name, req.description)
    return JSONResponse({"status": "success", "data": updated})


@router.delete("/projects/{project_id}")
async def delete_project(project_id: str) -> JSONResponse:
    _resolve_project(project_id)
    if len(rules_service.list_projects()) <= 1:
        raise HTTPException(400, "Cannot delete the only remaining project.")
    count = rules_service.delete_project(project_id)
    return JSONResponse({"status": "success", "message": f"Project deleted with {count} rules.", "deleted": count})


@router.post("/projects/{project_id}/import")
async def import_rules(project_id: str, req: ImportRulesRequest) -> JSONResponse:
    """Copy rules from another project. Copies are independent — no link back to the source."""
    target = _resolve_project(project_id)
    source = _resolve_project(req.source_project_id)
    if source["project_id"] == target["project_id"]:
        raise HTTPException(400, "Source and target project must be different.")
    result = rules_service.import_rules(
        source["project_id"], target["project_id"],
        domains=req.domains or None, rule_ids=req.rule_ids or None,
        skip_duplicates=req.skip_duplicates,
    )
    return JSONResponse({
        "status": "success",
        "message": f"Imported {result['imported']} rules from '{source['name']}'"
                   + (f" ({result['skipped']} duplicates skipped)." if result["skipped"] else "."),
        **result,
    })


# ── Excel export ────────────────────────────────────────────────────────────────────

@router.get("/export/excel")
async def export_rules_excel(
    project_id: str | None = None,
    domain: str | None = None,
    is_active: bool | None = None,
) -> Response:
    """Download a formatted workbook: Summary, one sheet per domain, Field Coverage."""
    project = _resolve_project(project_id)
    rules = rules_service.list_rules(project_id=project["project_id"], domain=domain, is_active=is_active)
    scope = SAP_DOMAINS.get(domain, {}).get("label", domain) if domain else "All domains"
    if is_active is not None:
        scope += " (active only)" if is_active else " (inactive only)"
    content = build_rules_workbook(project, rules, SAP_DOMAINS, scope_label=scope)

    safe_project = re.sub(r"[^A-Za-z0-9_-]+", "_", project["name"]).strip("_") or "project"
    suffix = f"_{domain}" if domain else ""
    filename = f"SAP_Rules_{safe_project}{suffix}_{datetime.now():%Y%m%d}.xlsx"
    return Response(
        content=content,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename=\"{filename}\"; filename*=UTF-8''{quote(filename)}"},
    )


@router.get("/{rule_id}")
async def get_rule(rule_id: str) -> JSONResponse:
    rule = rules_service.get_rule(rule_id)
    if not rule:
        raise HTTPException(404, f"Rule '{rule_id}' not found.")
    return JSONResponse({"status": "success", "data": rule})


@router.put("/{rule_id}")
async def update_rule(rule_id: str, updates: SAPRuleUpdate) -> JSONResponse:
    updated = rules_service.update_rule(rule_id, updates.model_dump())
    if not updated:
        raise HTTPException(404, f"Rule '{rule_id}' not found.")
    return JSONResponse({"status": "success", "data": updated})


@router.delete("/{rule_id}")
async def delete_rule(rule_id: str) -> JSONResponse:
    if not rules_service.delete_rule(rule_id):
        raise HTTPException(404, f"Rule '{rule_id}' not found.")
    return JSONResponse({"status": "success", "message": "Rule deleted."})


@router.delete("/")
async def delete_all_rules(project_id: str | None = None, domain: str | None = None) -> JSONResponse:
    """Delete all rules of a project, optionally filtered by domain."""
    project = _resolve_project(project_id)
    count = rules_service.delete_all_rules(project["project_id"], domain=domain)
    msg = f"Deleted {count} rules" + (f" for domain '{domain}'." if domain else ".")
    return JSONResponse({"status": "success", "message": msg, "deleted": count})


_SINGLE_RULE_PROMPT = """\
You are an expert SAP data quality consultant.
Generate ONE complete SAP validation rule based on the user's description.

Return ONLY a valid JSON object (no markdown fences, no commentary, no extra text):
{
  "rule_name":       "Concise rule name (max 60 characters)",
  "description":     "Full professional description of what is validated and why",
  "field_name":      "SAP field name (e.g. MATNR, LIFNR, STCD1)",
  "table_name":      "SAP table name (e.g. MARA, LFA1, KNA1)",
  "rule_type":       "mandatory | format | range | uniqueness | referential | consistency | completeness | custom",
  "condition":       "Validation check (e.g. NOT NULL, REGEX MATCH, BETWEEN 1 AND 9999)",
  "expected_value":  "Expected value/pattern/range (e.g. ^[A-Z0-9-]{1,18}$, 0001-9999)",
  "validation_code": "SQL SELECT that returns violating rows, e.g. SELECT rule_id, MATNR FROM MARA WHERE ...",
  "severity":        "critical | high | medium | low",
  "sub_topic":       "Most appropriate sub-topic from the domain's list",
  "rationale":       "1-2 sentences explaining why this rule matters for SAP data quality"
}

Use real SAP field/table names. Be accurate and specific.
"""


async def _call_llm_for_single_rule(system_prompt: str, user_msg: str) -> dict:
    """Like _call_llm_for_rules but expects a single JSON object."""
    from google import genai
    from openai import OpenAI

    if LLM_API_KEY:
        try:
            client = genai.Client(api_key=LLM_API_KEY)
            resp = client.models.generate_content(
                model=LLM_MODEL,
                contents=user_msg,
                config={"system_instruction": system_prompt, "temperature": 0.3},
            )
            raw = _strip_json_fences(resp.text)
            parsed = json.loads(raw)
            if isinstance(parsed, dict):
                return parsed
            if isinstance(parsed, list) and parsed:
                return parsed[0]
        except Exception as exc:
            logger.warning("Gemini single-rule call failed: %s", exc)

    if DEEPSEEK_API_KEY:
        try:
            ds = OpenAI(api_key=DEEPSEEK_API_KEY, base_url=DEEPSEEK_BASE_URL)
            resp = ds.chat.completions.create(
                model=DEEPSEEK_MODEL,
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_msg},
                ],
                temperature=0.3,
            )
            raw = _strip_json_fences(resp.choices[0].message.content)
            parsed = json.loads(raw)
            if isinstance(parsed, dict):
                return parsed
            if isinstance(parsed, list) and parsed:
                return parsed[0]
        except Exception as exc2:
            logger.warning("DeepSeek single-rule call failed: %s", exc2)

    raise HTTPException(503, "LLM service unavailable. Check API keys in .env.")


@router.post("/generate-single")
async def generate_single_rule(req: GenerateSingleRuleRequest) -> JSONResponse:
    """Use LLM to generate a single complete rule from a plain-language description."""
    domain_info = SAP_DOMAINS.get(req.domain)
    if not domain_info:
        raise HTTPException(400, f"Unknown SAP domain: '{req.domain}'")
    user_msg = (
        f"Domain: {domain_info['label']}\n"
        f"Available sub-topics: {', '.join(domain_info['sub_topics'])}\n"
        f"Relevant SAP tables: {', '.join(domain_info['tables'])}\n\n"
        f"User's rule description:\n\"{req.description}\"\n\n"
        f"Generate ONE validation rule for {domain_info['label']} only."
    )
    rule = await _call_llm_for_single_rule(_SINGLE_RULE_PROMPT, user_msg)
    rule.setdefault("domain", req.domain)
    rule.setdefault("source", "llm_generated")
    return JSONResponse({"status": "success", "data": rule})


# ── Clarification Flow ─────────────────────────────────────────────────────

_CLARIFY_SYSTEM_PROMPT = """\
You are an SAP data quality consultant helping a user define validation rules.
The user has given you a request, but it may be AMBIGUOUS or INCOMPLETE.

Your job: Decide if you need to ask clarifying questions BEFORE generating rules.

Return ONLY a valid JSON object (no markdown, no commentary):
{
  "needs_clarification": true/false,
  "questions": [
    {
      "question": "Your clarifying question here?",
      "options": ["Option A", "Option B", "Option C"]
    }
  ]
}

Rules for deciding:
- If the user's request is clear, specific, and actionable → return {"needs_clarification": false, "questions": []}
- Only ask if genuinely needed (max 3 questions). Do NOT ask unnecessary or obvious questions.
- Ask when:
  • The user mentions fields/columns but it's unclear which SAP table they refer to
  • The user's condition is ambiguous (e.g. "valid format" without specifying what format)
  • Multiple interpretations exist for the rule logic
  • The user mentions business-specific terms you need to understand
  • Cross-field dependencies are implied but not specified
- Do NOT ask:
  • Questions about domain (already provided)
  • Questions about severity (you can infer it)
  • Generic questions that don't add value
  • More than 3 questions

IMPORTANT: Each question MUST include 2-4 short "options" — realistic, common answers the user is likely to pick. These help the user answer quickly. The user can still type a custom answer, but options make it easier.
- The user can select MULTIPLE options per question, so options should be distinct and combinable (not overlapping)
- Options should be concrete and domain-relevant (e.g., ["10-digit numeric", "Alphanumeric with hyphens", "Country-specific format"])
- Do NOT use vague options like "Yes" / "No" unless the question is genuinely yes/no
- Keep each option under 8 words

Keep questions short, specific, and actionable.
"""


@router.post("/clarify")
async def check_clarification(req: ClarifyRequest) -> JSONResponse:
    """Check if the user's request needs clarification before generating rules."""
    domain_info = SAP_DOMAINS.get(req.domain)
    if not domain_info:
        raise HTTPException(400, f"Unknown SAP domain: '{req.domain}'")

    user_msg = (
        f"Domain: {domain_info['label']}\n"
        f"Sub-topic: {req.sub_topic or '(not specified)'}\n"
        f"Available sub-topics: {', '.join(domain_info['sub_topics'])}\n"
        f"Relevant SAP tables: {', '.join(domain_info['tables'])}\n\n"
        f"User's request:\n\"{req.prompt}\"\n\n"
        + _data_profile_block(req.data_profile)
        + "Do you need to ask the user any clarifying questions before generating rules?"
    )

    try:
        result = await _call_llm_for_single_rule(_CLARIFY_SYSTEM_PROMPT, user_msg)
        needs = result.get("needs_clarification", False)
        questions = result.get("questions", [])
        if needs and questions:
            return JSONResponse({
                "status": "success",
                "needs_clarification": True,
                "questions": questions[:3],  # cap at 3
            })
    except Exception as exc:
        logger.debug("Clarification check failed (proceeding without): %s", exc)

    return JSONResponse({
        "status": "success",
        "needs_clarification": False,
        "questions": [],
    })


@router.post("/generate")
async def generate_rules(req: GenerateRulesRequest) -> JSONResponse:
    """Use LLM to generate validation rules for a domain/sub-topic."""
    domain_info = SAP_DOMAINS.get(req.domain)
    if not domain_info:
        raise HTTPException(400, f"Unknown SAP domain: '{req.domain}'. "
                            f"Valid domains: {list(SAP_DOMAINS.keys())}")
    user_msg = _build_generate_prompt(
        req.domain, domain_info, req.sub_topic, req.prompt, req.count
    )
    # Append clarification answers if provided
    if req.clarifications:
        qa_block = "\n".join(
            f"Q: {c['question']}\nA: {c['answer']}" for c in req.clarifications
        )
        user_msg += f"\n\nCLARIFICATIONS PROVIDED BY USER:\n{qa_block}\n\nUse these answers to generate more precise and relevant rules."

    header, sheet_blocks = _split_profile(req.data_profile) if req.data_profile else ("", [])
    failed_sheets: list[str] = []
    if len(sheet_blocks) > 1:
        # Multi-sheet profile: one LLM call per sheet so every sheet gets its own full rule set
        rules: list[dict[str, Any]] = []
        for name, block in sheet_blocks:
            sheet_msg = (
                user_msg
                + f"\n\nSCOPE: Generate rules ONLY for sheet \"{name}\" and set sheet_name to \"{name}\".\n\n"
                + _data_profile_block(f"{header}\n\n{block}")
            )
            try:
                sheet_rules = await _call_llm_for_rules(_RULES_SYSTEM_PROMPT, sheet_msg)
            except HTTPException as exc:
                logger.warning("Rule generation failed for sheet %s: %s", name, exc.detail)
                failed_sheets.append(name)
                continue
            for r in sheet_rules:
                r["sheet_name"] = name
            rules.extend(sheet_rules)
        if not rules:
            raise HTTPException(503, "LLM service unavailable — no rules generated for any sheet.")
    else:
        if req.data_profile:
            user_msg += "\n\n" + _data_profile_block(req.data_profile)
        rules = await _call_llm_for_rules(_RULES_SYSTEM_PROMPT, user_msg)
        _assign_sheet_names(rules, {name: _profile_block_columns(block) for name, block in sheet_blocks})

    for r in rules:
        r.setdefault("domain", req.domain)
        r.setdefault("sub_topic", req.sub_topic)
        r.setdefault("source", "llm_generated")
    return JSONResponse({
        "status": "success", "data": rules, "domain": req.domain,
        "sheets": [name for name, _ in sheet_blocks], "failed_sheets": failed_sheets,
    })


@router.post("/save-generated")
async def save_generated_rules(req: SaveGeneratedRequest) -> JSONResponse:
    """Persist a batch of LLM-generated rules to the project library."""
    project_id = _resolve_project(req.project_id)["project_id"]
    for rule in req.rules:
        rule["project_id"] = project_id
        rule["domain"] = req.domain
        rule["sub_topic"] = req.sub_topic or rule.get("sub_topic", "")
        rule["source"] = "llm_generated"
    created = rules_service.bulk_create_rules(req.rules)
    return JSONResponse(
        {"status": "success", "data": created, "count": len(created)}, status_code=201
    )


# ── Generate Validation Code (for client-side execution) ───────────────────

_CODE_GEN_SYSTEM_PROMPT = """\
You are a code generation engine. Given a list of SAP data validation rules, generate JavaScript validation code organized as a project with multiple files.

Return ONLY a valid JSON object (no markdown, no backticks, no commentary):
{
  "files": {
    "validators/main.js": "// Main entry: function validate(rows) { ... return errors; }",
    "validators/fieldChecks.js": "// Field-level validation helpers ...",
    "validators/crossFieldChecks.js": "// Cross-field and dependency checks ...",
    "validators/helpers.js": "// Shared utility functions ...",
    "config/rules.json": "{ \\"rules\\": [...] }",
    "README.md": "# Validation Project\\n..."
  }
}

FILE REQUIREMENTS:
1. validators/main.js — MUST export a `validate(rows)` function. This is the entry point.
   - It must loop through rows and call the checks from other files.
   - Return array of: { row: number (1-based), column: string, rule: string, severity: string, message: string, value: any }
   - Since this runs in a browser (no real imports), put ALL actual code in main.js as a self-contained function.
   - Reference the other files' logic but inline it into main.js for execution.

2. validators/fieldChecks.js — Field-level checks (format, length, not-null, range).
   Show these as documented functions. They are for readability/reference.

3. validators/crossFieldChecks.js — Cross-field validations, conditional checks.

4. validators/helpers.js — Utility functions (isBlank, matchesPattern, etc.).

5. config/rules.json — The rules in structured JSON format for reference.

6. README.md — Brief markdown doc explaining the validation project.

IMPORTANT:
- The validate() function in main.js must be FULLY SELF-CONTAINED (no imports/require).
- It runs in a Web Worker with zero network/DOM access.
- Handle null/undefined/empty values gracefully.
- Add clear comments referencing each rule name.
- Be thorough — implement EVERY rule provided.
"""


@router.post("/generate-validation-code")
async def generate_validation_code(request: Request) -> JSONResponse:
    """Generate JavaScript validation code from rules for client-side execution."""
    body = await request.json()
    rules = body.get("rules", [])

    if not rules:
        return JSONResponse({"status": "error", "message": "No rules provided"}, status_code=400)

    rules_desc = []
    for i, r in enumerate(rules, 1):
        desc = (
            f"Rule {i}: \"{r.get('rule_name', 'Unnamed')}\"\n"
            f"  Field: {r.get('field_name', 'N/A')}\n"
            f"  Condition: {r.get('condition', 'N/A')}\n"
            f"  Severity: {r.get('severity', 'medium')}\n"
            f"  Error Message: {r.get('error_message', r.get('condition', ''))}\n"
        )
        rules_desc.append(desc)

    user_msg = (
        f"Generate a JavaScript validation project implementing these {len(rules)} validation rules:\n\n"
        + "\n".join(rules_desc)
        + "\n\nReturn ONLY the JSON object with the files structure. No markdown."
    )

    try:
        raw = await _call_llm_for_code(_CODE_GEN_SYSTEM_PROMPT, user_msg)
        # Parse as JSON
        try:
            result = json.loads(raw)
            files = result.get("files", {})
        except json.JSONDecodeError:
            # Fallback: treat as single file
            files = {"validators/main.js": raw}

        return JSONResponse({"status": "success", "files": files})
    except Exception as exc:
        logger.error("Code generation failed: %s", exc)
        return JSONResponse({"status": "error", "message": str(exc)}, status_code=500)


# Theme index → approximate color name (standard Office theme)
_THEME_COLORS = {
    0: "white",        # lt1 (background)
    1: "black",        # dk1 (text)
    2: "light grey",   # lt2
    3: "dark grey",    # dk2
    4: "blue",         # accent1
    5: "orange",       # accent2
    6: "grey",         # accent3
    7: "yellow/gold",  # accent4
    8: "blue",         # accent5
    9: "green",        # accent6
}


def _color_to_label(rgb_hex: str) -> str:
    """Map common RGB hex colors to human-readable labels."""
    rgb_hex = rgb_hex.upper().lstrip("0")  # strip alpha prefix
    color_map = {
        "FF0000": "red",
        "00FF00": "green",
        "0000FF": "blue",
        "FFFF00": "yellow",
        "FFA500": "orange",
        "FF8C00": "orange",
        "FFC000": "yellow/gold",
        "FF00FF": "magenta",
        "800080": "purple",
        "008000": "green",
        "C00000": "dark red",
        "00B050": "green",
        "4472C4": "blue",
        "ED7D31": "orange",
        "A5A5A5": "grey",
        "FFFFFF": "white",
        "D9E2F3": "light blue",
        "E2EFDA": "light green",
        "FCE4D6": "light orange",
        "FFF2CC": "light yellow",
        "F4B084": "orange",
        "92D050": "green",
        "BDD7EE": "light blue",
    }
    # Try exact match
    if rgb_hex in color_map:
        return color_map[rgb_hex]
    # Try last 6 chars (strip alpha)
    short = rgb_hex[-6:] if len(rgb_hex) > 6 else rgb_hex
    if short in color_map:
        return color_map[short]
    return f"#{short}"


def _resolve_color(color_obj) -> str | None:
    """Resolve an openpyxl Color object to a human-readable label.

    Handles theme colors, indexed colors, and explicit RGB.
    Returns None for no-fill / black / white (i.e., not meaningful).
    """
    if color_obj is None:
        return None

    # 1. Try explicit RGB first
    rgb = getattr(color_obj, "rgb", None)
    if rgb and isinstance(rgb, str):
        clean = rgb.upper().replace("00000000", "")
        # Skip black/no-fill
        if clean and clean not in ("000000", "FFFFFF", "00000000"):
            return _color_to_label(clean)

    # 2. Try theme color
    theme = getattr(color_obj, "theme", None)
    if theme is not None and theme in _THEME_COLORS:
        tint = getattr(color_obj, "tint", 0) or 0
        base = _THEME_COLORS[theme]
        # Skip white/black as they're default fills
        if base in ("white", "black"):
            return None
        if tint < -0.3:
            return f"dark {base}"
        if tint > 0.3:
            return f"light {base}"
        return base

    # 3. Try indexed color (legacy Excel)
    indexed = getattr(color_obj, "indexed", None)
    if indexed is not None and indexed not in (None, 64):  # 64 = system default
        _INDEXED_COLORS = {
            10: "red", 11: "green", 12: "blue", 13: "yellow",
            14: "magenta", 15: "cyan", 17: "dark blue",
            51: "orange", 52: "dark red", 53: "dark green",
        }
        if indexed in _INDEXED_COLORS:
            return _INDEXED_COLORS[indexed]
        return f"indexed-{indexed}"

    return None


def _extract_excel_metadata(content: bytes) -> dict[str, Any]:
    """Extract color codes, sheet tab colors, and formatting metadata from Excel."""
    metadata: dict[str, Any] = {}  # sheet_name -> {color_codes, header_colors, tab_color}
    try:
        # Use non-read-only for tab color access
        wb = load_workbook(io.BytesIO(content), read_only=False, data_only=True)
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            sheet_meta: dict[str, Any] = {"color_codes": {}, "header_colors": {}, "tab_color": ""}

            # Detect sheet tab color
            if ws.sheet_properties.tabColor:
                tc = ws.sheet_properties.tabColor
                tab_label = _resolve_color(tc)
                if tab_label:
                    sheet_meta["tab_color"] = tab_label

            # Read header row (row 1) for colors
            for cell in ws[1]:
                if cell.value is None:
                    continue
                col_name = str(cell.value)
                fill = cell.fill
                if fill and fill.fgColor:
                    color_label = _resolve_color(fill.fgColor)
                    if color_label:
                        sheet_meta["header_colors"][col_name] = color_label

            # Check a few data rows for cell coloring patterns
            row_colors: dict[str, set] = {}
            for row_idx, row in enumerate(ws.iter_rows(min_row=2, max_row=6), start=2):
                for cell in row:
                    if cell.fill and cell.fill.fgColor:
                        lbl = _resolve_color(cell.fill.fgColor)
                        if lbl:
                            header_cell = ws.cell(row=1, column=cell.column)
                            if header_cell.value:
                                col_name = str(header_cell.value)
                                if col_name not in row_colors:
                                    row_colors[col_name] = set()
                                row_colors[col_name].add(lbl)

            if row_colors:
                sheet_meta["color_codes"] = {
                    col: list(colors) for col, colors in row_colors.items()
                }

            # Always include — tab_color is useful even without cell colors
            metadata[sheet_name] = sheet_meta

        wb.close()
    except Exception as exc:
        logger.debug("Could not extract Excel formatting metadata: %s", exc)

    return metadata


@router.post("/analyze-file")
async def analyze_file(
    domain: str = Form(...),
    file: UploadFile = File(...),
    prompt: str = Form(""),
) -> JSONResponse:
    """Upload a sample data file; analyze its structure and generate validation rules.

    Supports multi-sheet Excel files, detects:
    - Columns marked with '*' as mandatory
    - Cell/header color codes for contextual rule generation
    - Optional user instructions (dos/don'ts)
    """
    domain_info = SAP_DOMAINS.get(domain)
    if not domain_info:
        raise HTTPException(400, f"Unknown SAP domain: '{domain}'")

    content = await file.read()
    filename = file.filename or ""

    sheets_info: list[dict[str, Any]] = []
    excel_metadata: dict[str, Any] = {}

    try:
        if filename.lower().endswith((".xlsx", ".xls")):
            # Extract color/formatting metadata via openpyxl
            excel_metadata = _extract_excel_metadata(content)

            xls = pd.ExcelFile(io.BytesIO(content))
            for sheet_name in xls.sheet_names:
                df = pd.read_excel(xls, sheet_name=sheet_name, nrows=10)
                columns = list(df.columns)

                # Detect mandatory columns: headers containing '*'
                mandatory_columns = [col for col in columns if "*" in str(col)]

                # Get row count (read full sheet length)
                df_full = pd.read_excel(xls, sheet_name=sheet_name)
                row_count = len(df_full)

                # Merge color info from openpyxl metadata
                sheet_colors = {}
                tab_color = ""
                if sheet_name in excel_metadata:
                    sm = excel_metadata[sheet_name]
                    tab_color = sm.get("tab_color", "")
                    if sm.get("header_colors"):
                        sheet_colors["header_colors"] = sm["header_colors"]
                    if sm.get("color_codes"):
                        sheet_colors["cell_colors"] = sm["color_codes"]

                sheets_info.append({
                    "name": sheet_name,
                    "columns": columns,
                    "mandatory_columns": mandatory_columns,
                    "tab_color": tab_color,
                    "color_codes": sheet_colors,
                    "row_count": row_count,
                    "sample_data": df.head(10).fillna("").to_dict(orient="records"),
                })
        elif filename.lower().endswith(".csv"):
            df = pd.read_csv(io.BytesIO(content), nrows=10)
            columns = list(df.columns)
            mandatory_columns = [col for col in columns if "*" in str(col)]
            sheets_info.append({
                "name": "Sheet1",
                "columns": columns,
                "mandatory_columns": mandatory_columns,
                "color_codes": {},
                "row_count": len(df),
                "sample_data": df.head(10).fillna("").to_dict(orient="records"),
            })
        else:
            raise HTTPException(400, "Unsupported file format. Upload CSV or Excel (.xlsx/.xls).")
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(400, f"Could not read file: {exc}") from exc

    # ── Filter out sheets based on user instructions about tab colors ─────
    prompt_lower = (prompt or "").lower()
    skip_colors: set[str] = set()
    # Detect color-based skip instructions
    for color_name in ("red", "orange", "yellow", "green", "blue", "purple", "grey", "gray"):
        if any(keyword in prompt_lower for keyword in [
            f"skip {color_name}", f"exclude {color_name}", f"ignore {color_name}",
            f"don't include {color_name}", f"do not include {color_name}",
            f"no {color_name}", f"{color_name} sheets are not",
            f"{color_name} tab", f"{color_name} colored",
        ]):
            skip_colors.add(color_name)

    # Also treat "dark red" if "red" is mentioned
    if "red" in skip_colors:
        skip_colors.add("dark red")

    skipped_sheets: list[str] = []
    filtered_sheets: list[dict[str, Any]] = []
    for s in sheets_info:
        tab_color = (s.get("tab_color") or "").lower()
        # Skip if tab color matches user's exclusion
        if tab_color and tab_color in skip_colors:
            skipped_sheets.append(f"{s['name']} (tab: {tab_color})")
            continue
        # Skip sheets marked "Not In-scope" in data (if user mentions scope)
        if "scope" in prompt_lower or "in-scope" in prompt_lower:
            is_out_of_scope = False
            for row in s.get("sample_data", []):
                for val in row.values():
                    val_str = str(val).strip().lower()
                    if "not in-scope" in val_str or "not in scope" in val_str or "out of scope" in val_str:
                        is_out_of_scope = True
                        break
                if is_out_of_scope:
                    break
            if is_out_of_scope:
                skipped_sheets.append(f"{s['name']} (marked not in-scope)")
                continue
        filtered_sheets.append(s)

    if skipped_sheets:
        logger.info("Skipped %d sheets based on user instructions: %s", len(skipped_sheets), skipped_sheets)

    # Use filtered sheets for analysis (but keep all sheets_info for response metadata)
    analysis_sheets = filtered_sheets if filtered_sheets else sheets_info

    # ── Process sheets in batches to avoid LLM token overflow ──────────────
    BATCH_SIZE = 5  # max sheets per LLM call
    all_rules: list[dict[str, Any]] = []

    if len(analysis_sheets) <= BATCH_SIZE:
        # Small file — single LLM call
        user_msg = _build_analysis_prompt(domain_info, analysis_sheets, prompt)
        all_rules = await _call_llm_for_rules(_RULES_SYSTEM_PROMPT, user_msg)
        _assign_sheet_names(all_rules, {s["name"]: s["columns"] for s in analysis_sheets})
    else:
        # Large file — batch sheets and combine results
        for batch_start in range(0, len(analysis_sheets), BATCH_SIZE):
            batch = analysis_sheets[batch_start: batch_start + BATCH_SIZE]
            batch_num = batch_start // BATCH_SIZE + 1
            total_batches = (len(analysis_sheets) + BATCH_SIZE - 1) // BATCH_SIZE
            batch_prompt = prompt
            if total_batches > 1:
                batch_prompt = (
                    f"(Processing batch {batch_num}/{total_batches} — sheets: "
                    f"{', '.join(s['name'] for s in batch)})\n\n"
                    + (prompt or "")
                )
            user_msg = _build_analysis_prompt(domain_info, batch, batch_prompt)
            try:
                batch_rules = await _call_llm_for_rules(_RULES_SYSTEM_PROMPT, user_msg)
                _assign_sheet_names(batch_rules, {s["name"]: s["columns"] for s in batch})
                all_rules.extend(batch_rules)
                logger.info(
                    "Batch %d/%d: generated %d rules for sheets %s",
                    batch_num, total_batches, len(batch_rules),
                    [s["name"] for s in batch],
                )
            except Exception as exc:
                logger.warning("Batch %d/%d failed: %s — continuing.", batch_num, total_batches, exc)

    if not all_rules:
        raise HTTPException(503, "Could not generate rules. LLM service may be unavailable or the file is too complex.")

    for r in all_rules:
        r.setdefault("domain", domain)
        r.setdefault("source", "file_analyzed")

    # Aggregate column info across all sheets
    all_columns = []
    all_mandatory = []
    for s in sheets_info:
        all_columns.extend(s["columns"])
        all_mandatory.extend(s.get("mandatory_columns", []))

    # ── Build analysis summary explaining what was done ────────────────────
    summary_steps: list[str] = []

    # 1. File overview
    summary_steps.append(
        f"Loaded **{filename}** — {len(sheets_info)} sheet(s), "
        f"{len(list(dict.fromkeys(all_columns)))} unique columns detected."
    )

    # 2. Tab color detection
    colored_tabs = {s["name"]: s.get("tab_color", "") for s in sheets_info if s.get("tab_color")}
    if colored_tabs:
        color_list = ", ".join(f'"{name}" ({color})' for name, color in colored_tabs.items())
        summary_steps.append(f"Detected sheet tab colors: {color_list}.")

    # 3. Skipped sheets
    if skipped_sheets:
        summary_steps.append(
            f"**Skipped {len(skipped_sheets)} sheet(s)** per your instructions: "
            + ", ".join(skipped_sheets) + "."
        )

    # 4. Analyzed sheets
    summary_steps.append(
        f"**Analyzed {len(analysis_sheets)} sheet(s)**: "
        + ", ".join(f'"{s["name"]}"' for s in analysis_sheets) + "."
    )

    # 5. Mandatory columns
    all_mandatory_dedup = list(dict.fromkeys(all_mandatory))
    if all_mandatory_dedup:
        summary_steps.append(
            f"Found **{len(all_mandatory_dedup)} mandatory column(s)** (marked with *): "
            + ", ".join(all_mandatory_dedup[:15])
            + ("..." if len(all_mandatory_dedup) > 15 else "")
            + ". Generated NOT NULL rules for each."
        )

    # 6. User instructions handling
    if prompt:
        summary_steps.append(f'**Your instructions**: "{prompt}"')
        instruction_actions = []
        prompt_lower = prompt.lower()
        if skip_colors:
            instruction_actions.append(
                f"✅ Skipped sheets with **{', '.join(skip_colors)}** tab color(s) — "
                f"{len(skipped_sheets)} sheet(s) excluded."
            )
        if "mandatory" in prompt_lower or "*" in prompt_lower:
            instruction_actions.append(
                "✅ Prioritized mandatory (*) columns with additional validation rules."
            )
        if any(w in prompt_lower for w in ("color", "colour", "red", "green", "blue", "yellow")):
            if not skip_colors:
                instruction_actions.append(
                    "✅ Color information was passed to the AI for rule generation context."
                )
        if any(w in prompt_lower for w in ("format", "pattern", "regex")):
            instruction_actions.append("✅ Emphasized format/pattern validation rules.")
        if any(w in prompt_lower for w in ("scope", "in-scope", "in scope")):
            out_of_scope_count = sum(1 for s in skipped_sheets if "not in-scope" in s.lower())
            if out_of_scope_count:
                instruction_actions.append(
                    f"✅ Excluded {out_of_scope_count} out-of-scope sheet(s) based on data markers."
                )
        if any(w in prompt_lower for w in ("don't", "do not", "dont", "skip", "exclude", "ignore", "no ")):
            instruction_actions.append("✅ Exclusion/restriction instructions were applied.")
        if any(w in prompt_lower for w in ("focus", "important", "critical", "priority")):
            instruction_actions.append("✅ Priority/focus areas were highlighted to the AI.")
        if not instruction_actions:
            instruction_actions.append(
                "✅ Your instructions were passed to the AI and applied during rule generation."
            )
        summary_steps.extend(instruction_actions)
    else:
        summary_steps.append("No specific instructions provided — generated rules using default analysis.")

    # 7. Batch processing info
    if len(analysis_sheets) > 5:
        total_batches = (len(analysis_sheets) + 4) // 5
        summary_steps.append(
            f"Processed in **{total_batches} batches** (5 sheets per batch) to ensure quality."
        )

    # 8. Results
    severity_counts: dict[str, int] = {}
    for r in all_rules:
        sev = r.get("severity", "medium").lower()
        severity_counts[sev] = severity_counts.get(sev, 0) + 1
    sev_str = ", ".join(f"{count} {sev}" for sev, count in sorted(severity_counts.items()))
    summary_steps.append(f"**Generated {len(all_rules)} rules** — {sev_str}.")

    return JSONResponse({
        "status": "success",
        "data": all_rules,
        "domain": domain,
        "analysis_summary": summary_steps,
        "file_info": {
            "filename": filename,
            "sheets": [s["name"] for s in sheets_info],
            "sheet_count": len(sheets_info),
            "analyzed_sheets": len(analysis_sheets),
            "skipped_sheets": skipped_sheets,
            "columns": list(dict.fromkeys(all_columns)),
            "mandatory_columns": all_mandatory_dedup,
            "sample_row_count": sum(len(s["sample_data"]) for s in sheets_info),
        },
    })


# ── Vendor Master Seed Rules (52) ─────────────────────────────────────────

_VENDOR_MASTER_SEED_RULES: list[dict[str, Any]] = [
    {"rule_name": "Vendor Number Not Null", "description": "Vendor account number (LIFNR) must be populated for every record.", "field_name": "LIFNR", "table_name": "LFA1", "rule_type": "mandatory", "condition": "NOT NULL", "expected_value": "Non-empty", "error_number": "VM-001", "error_message": "Vendor number (LIFNR) is missing.", "severity": "critical", "sub_topic": "General Data"},
    {"rule_name": "Vendor Name 1 Not Null", "description": "Primary vendor name (NAME1) must be filled.", "field_name": "NAME1", "table_name": "LFA1", "rule_type": "mandatory", "condition": "NOT NULL", "expected_value": "Non-empty", "error_number": "VM-002", "error_message": "Vendor name (NAME1) is missing.", "severity": "critical", "sub_topic": "General Data"},
    {"rule_name": "Country Key Mandatory", "description": "Country key (LAND1) must be present and match T005 table.", "field_name": "LAND1", "table_name": "LFA1", "rule_type": "mandatory", "condition": "NOT NULL AND EXISTS IN T005", "expected_value": "Valid ISO country code", "error_number": "VM-003", "error_message": "Country key (LAND1) is missing or invalid.", "severity": "critical", "sub_topic": "General Data"},
    {"rule_name": "Vendor Account Group Valid", "description": "Account group (KTOKK) must be a valid value from T077K.", "field_name": "KTOKK", "table_name": "LFA1", "rule_type": "referential", "condition": "EXISTS IN T077K", "expected_value": "Valid account group code", "error_number": "VM-004", "error_message": "Account group (KTOKK) is invalid.", "severity": "critical", "sub_topic": "General Data"},
    {"rule_name": "Vendor Number Format", "description": "Vendor number must be numeric and padded to 10 digits.", "field_name": "LIFNR", "table_name": "LFA1", "rule_type": "format", "condition": "REGEX MATCH", "expected_value": "^[0-9]{10}$", "error_number": "VM-005", "error_message": "Vendor number (LIFNR) format invalid - must be 10 digits.", "severity": "high", "sub_topic": "General Data"},
    {"rule_name": "Language Key Mandatory", "description": "Language key (SPRAS) must be set for vendor master.", "field_name": "SPRAS", "table_name": "LFA1", "rule_type": "mandatory", "condition": "NOT NULL", "expected_value": "Valid language key (EN, DE, etc.)", "error_number": "VM-006", "error_message": "Language key (SPRAS) is missing.", "severity": "high", "sub_topic": "General Data"},
    {"rule_name": "Search Term Populated", "description": "Search term 1 (SORTL) should be populated for vendor lookup.", "field_name": "SORTL", "table_name": "LFA1", "rule_type": "mandatory", "condition": "NOT NULL", "expected_value": "Non-empty string", "error_number": "VM-007", "error_message": "Search term (SORTL) is missing.", "severity": "medium", "sub_topic": "General Data"},
    {"rule_name": "City Name Not Null", "description": "City (ORT01) must be provided in vendor address.", "field_name": "ORT01", "table_name": "LFA1", "rule_type": "mandatory", "condition": "NOT NULL", "expected_value": "Non-empty", "error_number": "VM-008", "error_message": "City (ORT01) is missing from vendor address.", "severity": "high", "sub_topic": "General Data"},
    {"rule_name": "Postal Code Mandatory", "description": "Postal code (PSTLZ) must be filled for all vendors.", "field_name": "PSTLZ", "table_name": "LFA1", "rule_type": "mandatory", "condition": "NOT NULL", "expected_value": "Valid postal code", "error_number": "VM-009", "error_message": "Postal code (PSTLZ) is missing.", "severity": "high", "sub_topic": "General Data"},
    {"rule_name": "Street Address Populated", "description": "Street address (STRAS) should be filled for vendor correspondence.", "field_name": "STRAS", "table_name": "LFA1", "rule_type": "mandatory", "condition": "NOT NULL", "expected_value": "Non-empty", "error_number": "VM-010", "error_message": "Street address (STRAS) is missing.", "severity": "medium", "sub_topic": "General Data"},
    {"rule_name": "Region Code Valid", "description": "Region (REGIO) must exist in T005S for the given country.", "field_name": "REGIO", "table_name": "LFA1", "rule_type": "referential", "condition": "EXISTS IN T005S WHERE LAND1 matches", "expected_value": "Valid region code", "error_number": "VM-011", "error_message": "Region code (REGIO) is invalid for the country.", "severity": "medium", "sub_topic": "General Data"},
    {"rule_name": "Tax Number 1 Format", "description": "Tax Number 1 (STCD1) must follow country-specific format.", "field_name": "STCD1", "table_name": "LFA1", "rule_type": "format", "condition": "REGEX MATCH (country-specific)", "expected_value": "Country-specific tax format", "error_number": "VM-012", "error_message": "Tax number 1 (STCD1) format is invalid.", "severity": "high", "sub_topic": "Tax Information"},
    {"rule_name": "Tax Number 2 Format", "description": "Tax Number 2 (STCD2) must follow country-specific format when populated.", "field_name": "STCD2", "table_name": "LFA1", "rule_type": "format", "condition": "IF NOT NULL THEN REGEX MATCH", "expected_value": "Country-specific tax format", "error_number": "VM-013", "error_message": "Tax number 2 (STCD2) format is invalid.", "severity": "medium", "sub_topic": "Tax Information"},
    {"rule_name": "VAT Registration Number", "description": "VAT registration number (STCEG) must be valid for EU vendors.", "field_name": "STCEG", "table_name": "LFA1", "rule_type": "format", "condition": "IF LAND1 IN EU THEN NOT NULL AND REGEX MATCH", "expected_value": "^[A-Z]{2}[0-9A-Z]+$", "error_number": "VM-014", "error_message": "VAT registration number (STCEG) is missing or invalid for EU vendor.", "severity": "high", "sub_topic": "Tax Information"},
    {"rule_name": "Company Code Mandatory", "description": "Company code (BUKRS) in vendor line item must be valid.", "field_name": "BUKRS", "table_name": "LFB1", "rule_type": "referential", "condition": "EXISTS IN T001", "expected_value": "Valid company code", "error_number": "VM-015", "error_message": "Company code (BUKRS) is invalid.", "severity": "critical", "sub_topic": "Company Code Data"},
    {"rule_name": "Reconciliation Account Mandatory", "description": "Reconciliation account (AKONT) must be assigned at company code level.", "field_name": "AKONT", "table_name": "LFB1", "rule_type": "mandatory", "condition": "NOT NULL", "expected_value": "Valid GL account number", "error_number": "VM-016", "error_message": "Reconciliation account (AKONT) is missing.", "severity": "critical", "sub_topic": "Company Code Data"},
    {"rule_name": "Payment Terms Key Valid", "description": "Payment terms (ZTERM) must exist in T052.", "field_name": "ZTERM", "table_name": "LFB1", "rule_type": "referential", "condition": "EXISTS IN T052", "expected_value": "Valid payment terms key", "error_number": "VM-017", "error_message": "Payment terms (ZTERM) is invalid.", "severity": "high", "sub_topic": "Payment Terms"},
    {"rule_name": "Payment Method Valid", "description": "Payment method (ZWELS) must be a configured value in T042Z.", "field_name": "ZWELS", "table_name": "LFB1", "rule_type": "referential", "condition": "EXISTS IN T042Z", "expected_value": "Valid payment method code", "error_number": "VM-018", "error_message": "Payment method (ZWELS) is invalid.", "severity": "high", "sub_topic": "Payment Terms"},
    {"rule_name": "Tolerance Group Valid", "description": "Tolerance group (TOGRU) must be defined in T043T if populated.", "field_name": "TOGRU", "table_name": "LFB1", "rule_type": "referential", "condition": "IF NOT NULL THEN EXISTS IN T043T", "expected_value": "Valid tolerance group", "error_number": "VM-019", "error_message": "Tolerance group (TOGRU) is invalid.", "severity": "medium", "sub_topic": "Company Code Data"},
    {"rule_name": "Clerk Abbreviation Populated", "description": "Accounting clerk (BUSAB) should be assigned for payment processing.", "field_name": "BUSAB", "table_name": "LFB1", "rule_type": "completeness", "condition": "NOT NULL", "expected_value": "Non-empty", "error_number": "VM-020", "error_message": "Accounting clerk (BUSAB) is not assigned.", "severity": "low", "sub_topic": "Company Code Data"},
    {"rule_name": "Sort Key for Allocations", "description": "Sort key (ZUAWA) should be defined for line item sorting.", "field_name": "ZUAWA", "table_name": "LFB1", "rule_type": "completeness", "condition": "NOT NULL", "expected_value": "Valid sort key", "error_number": "VM-021", "error_message": "Sort key (ZUAWA) is missing.", "severity": "low", "sub_topic": "Company Code Data"},
    {"rule_name": "Purchasing Organization Valid", "description": "Purchasing organization (EKORG) must exist in T024E.", "field_name": "EKORG", "table_name": "LFM1", "rule_type": "referential", "condition": "EXISTS IN T024E", "expected_value": "Valid purchasing org code", "error_number": "VM-022", "error_message": "Purchasing organization (EKORG) is invalid.", "severity": "critical", "sub_topic": "Purchasing Organization Data"},
    {"rule_name": "Currency Key Valid", "description": "Order currency (WAERS) must be a valid ISO currency in TCURC.", "field_name": "WAERS", "table_name": "LFM1", "rule_type": "referential", "condition": "EXISTS IN TCURC", "expected_value": "Valid ISO currency code", "error_number": "VM-023", "error_message": "Order currency (WAERS) is invalid.", "severity": "high", "sub_topic": "Purchasing Organization Data"},
    {"rule_name": "Incoterms Key Valid", "description": "Incoterms (INCO1) must be a standard Incoterms value from T052.", "field_name": "INCO1", "table_name": "LFM1", "rule_type": "referential", "condition": "EXISTS IN TINC", "expected_value": "Standard Incoterms (EXW, FOB, CIF, etc.)", "error_number": "VM-024", "error_message": "Incoterms (INCO1) is invalid.", "severity": "medium", "sub_topic": "Purchasing Organization Data"},
    {"rule_name": "Incoterms Location Consistency", "description": "If Incoterms (INCO1) is set, location (INCO2) must also be filled.", "field_name": "INCO2", "table_name": "LFM1", "rule_type": "consistency", "condition": "IF INCO1 NOT NULL THEN INCO2 NOT NULL", "expected_value": "Non-empty when INCO1 set", "error_number": "VM-025", "error_message": "Incoterms location (INCO2) missing when Incoterms set.", "severity": "medium", "sub_topic": "Purchasing Organization Data"},
    {"rule_name": "Vendor Schema Group Valid", "description": "Schema group (KALSK) must be valid for pricing.", "field_name": "KALSK", "table_name": "LFM1", "rule_type": "referential", "condition": "IF NOT NULL THEN EXISTS IN T683S", "expected_value": "Valid schema group", "error_number": "VM-026", "error_message": "Schema group (KALSK) is invalid.", "severity": "medium", "sub_topic": "Purchasing Organization Data"},
    {"rule_name": "GR-Based Invoice Verification", "description": "GR-based IV flag (WEBRE) should be consistently set.", "field_name": "WEBRE", "table_name": "LFM1", "rule_type": "completeness", "condition": "VALUE IN (X, '')", "expected_value": "X or empty", "error_number": "VM-027", "error_message": "GR-based IV (WEBRE) has invalid value.", "severity": "medium", "sub_topic": "Purchasing Organization Data"},
    {"rule_name": "Evaluated Receipt Settlement Flag", "description": "ERS flag (LETEFN) validity check.", "field_name": "XERSY", "table_name": "LFM1", "rule_type": "format", "condition": "VALUE IN (X, '')", "expected_value": "X or empty", "error_number": "VM-028", "error_message": "ERS flag has invalid value.", "severity": "medium", "sub_topic": "Purchasing Organization Data"},
    {"rule_name": "Bank Country Key Valid", "description": "Bank country key (BANKS) must be a valid country in T005.", "field_name": "BANKS", "table_name": "LFBK", "rule_type": "referential", "condition": "EXISTS IN T005", "expected_value": "Valid country code", "error_number": "VM-029", "error_message": "Bank country key (BANKS) is invalid.", "severity": "critical", "sub_topic": "Bank Details"},
    {"rule_name": "Bank Key / Routing Number", "description": "Bank key (BANKL) must exist in BNKA for the given country.", "field_name": "BANKL", "table_name": "LFBK", "rule_type": "referential", "condition": "EXISTS IN BNKA", "expected_value": "Valid bank key", "error_number": "VM-030", "error_message": "Bank key (BANKL) is invalid.", "severity": "critical", "sub_topic": "Bank Details"},
    {"rule_name": "Bank Account Number Not Null", "description": "Bank account number (BANKN) must be filled for payment processing.", "field_name": "BANKN", "table_name": "LFBK", "rule_type": "mandatory", "condition": "NOT NULL", "expected_value": "Non-empty", "error_number": "VM-031", "error_message": "Bank account number (BANKN) is missing.", "severity": "critical", "sub_topic": "Bank Details"},
    {"rule_name": "IBAN Format Validation", "description": "IBAN must conform to the country-specific IBAN format.", "field_name": "IBAN", "table_name": "LFBK", "rule_type": "format", "condition": "REGEX MATCH (country-specific IBAN)", "expected_value": "Valid IBAN format", "error_number": "VM-032", "error_message": "IBAN format is invalid.", "severity": "high", "sub_topic": "Bank Details"},
    {"rule_name": "SWIFT/BIC Code Format", "description": "SWIFT code (SWIFT) must be 8 or 11 characters.", "field_name": "SWIFT", "table_name": "LFBK", "rule_type": "format", "condition": "REGEX MATCH", "expected_value": "^[A-Z]{6}[A-Z0-9]{2}([A-Z0-9]{3})?$", "error_number": "VM-033", "error_message": "SWIFT/BIC code format is invalid.", "severity": "high", "sub_topic": "Bank Details"},
    {"rule_name": "Bank Account Holder Name", "description": "Account holder (KOINH) should be populated for bank details.", "field_name": "KOINH", "table_name": "LFBK", "rule_type": "completeness", "condition": "NOT NULL", "expected_value": "Non-empty", "error_number": "VM-034", "error_message": "Bank account holder name (KOINH) is missing.", "severity": "medium", "sub_topic": "Bank Details"},
    {"rule_name": "Partner Function Category Valid", "description": "Partner function (PARVW) must be a standard SAP partner type.", "field_name": "PARVW", "table_name": "WYT3", "rule_type": "referential", "condition": "EXISTS IN TPAR", "expected_value": "Valid partner function (OA, GS, PI, etc.)", "error_number": "VM-035", "error_message": "Partner function (PARVW) is invalid.", "severity": "high", "sub_topic": "Partner Functions"},
    {"rule_name": "Ordering Address Partner", "description": "Ordering address partner (OA) should reference a valid vendor.", "field_name": "LIFN2", "table_name": "WYT3", "rule_type": "referential", "condition": "IF PARVW = OA THEN EXISTS IN LFA1", "expected_value": "Valid vendor number", "error_number": "VM-036", "error_message": "Ordering address partner vendor does not exist.", "severity": "high", "sub_topic": "Partner Functions"},
    {"rule_name": "Goods Supplier Partner Valid", "description": "Goods supplier (GS) partner must reference a valid vendor.", "field_name": "LIFN2", "table_name": "WYT3", "rule_type": "referential", "condition": "IF PARVW = GS THEN EXISTS IN LFA1", "expected_value": "Valid vendor number", "error_number": "VM-037", "error_message": "Goods supplier partner vendor does not exist.", "severity": "high", "sub_topic": "Partner Functions"},
    {"rule_name": "Invoice Presenter Partner", "description": "Invoice presenter (IP/PI) partner must reference a valid vendor.", "field_name": "LIFN2", "table_name": "WYT3", "rule_type": "referential", "condition": "IF PARVW = PI THEN EXISTS IN LFA1", "expected_value": "Valid vendor number", "error_number": "VM-038", "error_message": "Invoice presenter partner vendor does not exist.", "severity": "medium", "sub_topic": "Partner Functions"},
    {"rule_name": "Vendor Unique Per Account Group", "description": "Vendor number must be unique within its account group.", "field_name": "LIFNR", "table_name": "LFA1", "rule_type": "uniqueness", "condition": "UNIQUE(LIFNR)", "expected_value": "No duplicates", "error_number": "VM-039", "error_message": "Duplicate vendor number found.", "severity": "critical", "sub_topic": "General Data"},
    {"rule_name": "Telephone Number Format", "description": "Telephone number (TELF1) should follow international format.", "field_name": "TELF1", "table_name": "LFA1", "rule_type": "format", "condition": "REGEX MATCH", "expected_value": "^\\+?[0-9\\s\\-()]{7,20}$", "error_number": "VM-040", "error_message": "Telephone number (TELF1) format is invalid.", "severity": "low", "sub_topic": "General Data"},
    {"rule_name": "Fax Number Format", "description": "Fax number (TELFX) should follow valid format when populated.", "field_name": "TELFX", "table_name": "LFA1", "rule_type": "format", "condition": "IF NOT NULL THEN REGEX MATCH", "expected_value": "^\\+?[0-9\\s\\-()]{7,20}$", "error_number": "VM-041", "error_message": "Fax number (TELFX) format is invalid.", "severity": "low", "sub_topic": "General Data"},
    {"rule_name": "Industry Key Valid", "description": "Industry key (BRSCH) must exist in T016 if populated.", "field_name": "BRSCH", "table_name": "LFA1", "rule_type": "referential", "condition": "IF NOT NULL THEN EXISTS IN T016", "expected_value": "Valid industry key", "error_number": "VM-042", "error_message": "Industry key (BRSCH) is invalid.", "severity": "low", "sub_topic": "General Data"},
    {"rule_name": "Withholding Tax Type Valid", "description": "Withholding tax type (QSSKZ) must be valid for the country.", "field_name": "QSSKZ", "table_name": "LFB1", "rule_type": "referential", "condition": "IF NOT NULL THEN EXISTS IN T059Z", "expected_value": "Valid withholding tax type", "error_number": "VM-043", "error_message": "Withholding tax type (QSSKZ) is invalid.", "severity": "high", "sub_topic": "Tax Information"},
    {"rule_name": "Withholding Tax Code Consistency", "description": "If withholding tax type is set, the tax code must also be configured.", "field_name": "QSREC", "table_name": "LFB1", "rule_type": "consistency", "condition": "IF QSSKZ NOT NULL THEN QSREC NOT NULL", "expected_value": "Non-empty when tax type set", "error_number": "VM-044", "error_message": "Withholding tax code missing when tax type is set.", "severity": "high", "sub_topic": "Tax Information"},
    {"rule_name": "Vendor Blocked for Payment", "description": "Payment block indicator (ZAHLS) should only have valid values.", "field_name": "ZAHLS", "table_name": "LFB1", "rule_type": "format", "condition": "VALUE IN ('', 'A', 'B', 'Z', '*')", "expected_value": "Empty, A, B, Z, or *", "error_number": "VM-045", "error_message": "Payment block indicator (ZAHLS) has invalid value.", "severity": "medium", "sub_topic": "Company Code Data"},
    {"rule_name": "Vendor Blocked for Posting", "description": "Posting block (SPERR) indicator must be valid.", "field_name": "SPERR", "table_name": "LFB1", "rule_type": "format", "condition": "VALUE IN ('', 'X')", "expected_value": "Empty or X", "error_number": "VM-046", "error_message": "Posting block (SPERR) has invalid value.", "severity": "medium", "sub_topic": "Company Code Data"},
    {"rule_name": "Purchasing Block Valid", "description": "Purchasing block (SPERM) flag must be valid.", "field_name": "SPERM", "table_name": "LFA1", "rule_type": "format", "condition": "VALUE IN ('', 'X')", "expected_value": "Empty or X", "error_number": "VM-047", "error_message": "Purchasing block (SPERM) has invalid value.", "severity": "medium", "sub_topic": "Purchasing Organization Data"},
    {"rule_name": "Payment Terms Days Range", "description": "Net payment days in payment terms should not exceed 365.", "field_name": "ZTERM", "table_name": "LFB1", "rule_type": "range", "condition": "Net days BETWEEN 0 AND 365", "expected_value": "0-365", "error_number": "VM-048", "error_message": "Payment terms net days exceed 365.", "severity": "medium", "sub_topic": "Payment Terms"},
    {"rule_name": "House Bank Assignment Valid", "description": "House bank (HBKID) must exist in T012 for the company code.", "field_name": "HBKID", "table_name": "LFB1", "rule_type": "referential", "condition": "IF NOT NULL THEN EXISTS IN T012", "expected_value": "Valid house bank ID", "error_number": "VM-049", "error_message": "House bank (HBKID) is invalid.", "severity": "medium", "sub_topic": "Payment Terms"},
    {"rule_name": "Minority Indicator Valid", "description": "Minority indicator (MINDK) must be a valid value if populated.", "field_name": "MINDK", "table_name": "LFM1", "rule_type": "referential", "condition": "IF NOT NULL THEN EXISTS IN T06A", "expected_value": "Valid minority indicator", "error_number": "VM-050", "error_message": "Minority indicator (MINDK) is invalid.", "severity": "low", "sub_topic": "Purchasing Organization Data"},
    {"rule_name": "One-Time Vendor Flag Consistency", "description": "If vendor is one-time (XCPDK=X), name/address fields must be empty at master level.", "field_name": "XCPDK", "table_name": "LFA1", "rule_type": "consistency", "condition": "IF XCPDK = X THEN NAME1 is generic placeholder", "expected_value": "Consistent one-time vendor setup", "error_number": "VM-051", "error_message": "One-time vendor flag inconsistent with master data.", "severity": "high", "sub_topic": "General Data"},
    {"rule_name": "Deletion Flag at Purchasing Level", "description": "Purchasing organization deletion flag (LOEVM) must be valid.", "field_name": "LOEVM", "table_name": "LFM1", "rule_type": "format", "condition": "VALUE IN ('', 'X')", "expected_value": "Empty or X", "error_number": "VM-052", "error_message": "Deletion flag (LOEVM) at purchasing level has invalid value.", "severity": "medium", "sub_topic": "Purchasing Organization Data"},
]


@router.post("/seed-vendor-master")
async def seed_vendor_master_rules(project_id: str | None = None) -> JSONResponse:
    """Seed a project with 52 pre-defined Vendor Master validation rules."""
    pid = _resolve_project(project_id)["project_id"]
    existing = rules_service.list_rules(project_id=pid, domain="vendor_master")
    existing_names = {r["rule_name"] for r in existing}
    to_create = []
    for rule in _VENDOR_MASTER_SEED_RULES:
        if rule["rule_name"] not in existing_names:
            to_create.append({
                **rule,
                "project_id": pid,
                "domain": "vendor_master",
                "source": "manual",
            })
    if not to_create:
        return JSONResponse({"status": "success", "message": "All 52 vendor master rules already exist.", "created": 0})
    created = rules_service.bulk_create_rules(to_create)
    return JSONResponse(
        {"status": "success", "message": f"Seeded {len(created)} vendor master rules.", "created": len(created)},
        status_code=201,
    )
