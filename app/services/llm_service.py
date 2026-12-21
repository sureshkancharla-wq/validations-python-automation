"""LLM service — parses the user's natural-language question into structured
comparison parameters using Google Generative AI (Gemini) with DeepSeek fallback."""

from __future__ import annotations

import json
import logging
import re
from typing import Any

from app.services import ai

logger = logging.getLogger(__name__)

_SYSTEM_PROMPT = """\
You are a data-comparison assistant.  The user will describe how to compare two
Excel files.  You must return ONLY a valid JSON object (no markdown fences, no
explanation) with these fields:

{
  "primary_keys": ["<column_name>", ...],
  "compare_columns": null or ["<col>", ...],
  "summary_mode": true/false
}

Rules:
- "primary_keys": list of column names to use as the row-matching key.
  If the user says "composite key" list all parts.  Use EXACT column names
  from the provided metadata.
- "compare_columns": null means compare ALL non-key columns.
  If the user asks to compare only specific columns, list them.
- "summary_mode": true only if the user explicitly requests a summary across
  all sheets; otherwise false.

Important:
- File 1 (preload) is ALWAYS the source of truth.  All column names in
  "primary_keys" and "compare_columns" must come from File 1's metadata.
  The output should use File 1's column structure.
- Match column names EXACTLY (case-sensitive) as they appear in File 1's
  metadata.
- If a column the user mentions doesn't exist in File 1's metadata, pick the
  closest match from File 1.
- Always return raw JSON, nothing else.
"""


def _build_user_message(
    question: str,
    pre_meta: dict[str, Any],
    post_meta: dict[str, Any],
) -> str:
    """Build the user-side prompt containing the question + file metadata."""
    lines = [
        f"User question: {question}",
        "",
        "=== File 1 (preload) ===",
        f"Filename: {pre_meta.get('original_filename', '?')}",
    ]
    for sn in pre_meta.get("sheet_names", []):
        cols = pre_meta.get("column_names", {}).get(sn, [])
        lines.append(f"  Sheet '{sn}': columns = {cols}")

    lines += [
        "",
        "=== File 2 (postload) ===",
        f"Filename: {post_meta.get('original_filename', '?')}",
    ]
    for sn in post_meta.get("sheet_names", []):
        cols = post_meta.get("column_names", {}).get(sn, [])
        lines.append(f"  Sheet '{sn}': columns = {cols}")

    return "\n".join(lines)


def _extract_json(text: str) -> dict:
    """Extract the first JSON object from the LLM response text."""
    # Strip markdown code fences if present
    text = re.sub(r"```(?:json)?\s*", "", text)
    text = re.sub(r"```", "", text)
    text = text.strip()
    return json.loads(text)


def parse_question(
    question: str,
    pre_meta: dict[str, Any],
    post_meta: dict[str, Any],
) -> dict[str, Any]:
    """Call the LLM and return structured comparison parameters.

    Returns dict with keys: primary_keys, compare_columns, summary_mode.
    Falls back to auto-detect defaults if the LLM call fails.
    """
    user_msg = _build_user_message(question, pre_meta, post_meta)

    def usable(raw: str) -> dict[str, Any]:
        params = _extract_json(raw)
        if not isinstance(params.get("primary_keys"), list) or not params["primary_keys"]:
            raise ValueError("no primary_keys in the answer")
        return {
            "primary_keys": params["primary_keys"],
            "compare_columns": params.get("compare_columns"),
            "summary_mode": bool(params.get("summary_mode", False)),
        }

    try:
        return ai.complete(_SYSTEM_PROMPT, user_msg, temperature=0.0, accept=usable)
    except ai.AIUnavailable as exc:
        logger.warning("No AI answer (%s), falling back to auto-detect.", exc)

    return {
        "primary_keys": None,
        "compare_columns": None,
        "summary_mode": False,
    }
