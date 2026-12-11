"""Error recovery service — wraps code execution with a 3-retry loop."""

from __future__ import annotations

import subprocess
import sys
import traceback
from pathlib import Path
from typing import Any, Callable

from app.config import MAX_RETRIES
from app.models.schemas import AttemptRecord, ErrorResponse


def _classify_error(exc: Exception) -> tuple[str, str]:
    """Return (category, suggested_fix_description)."""
    name = type(exc).__name__
    msg = str(exc)

    if isinstance(exc, ModuleNotFoundError):
        module = msg.split("'")[1] if "'" in msg else msg
        return "import_dependency", f"pip install {module}"

    if isinstance(exc, FileNotFoundError):
        return "file_path", "Verify the file path exists and is accessible"

    if isinstance(exc, KeyError):
        return "data_schema", f"Column {msg} not found — inspect sheet columns and adjust"

    if isinstance(exc, MemoryError):
        return "memory", "Switch to chunked processing or PySpark"

    if isinstance(exc, (TypeError, ValueError)):
        return "type_cast", "Add type coercion or null handling"

    return "unknown", "Apply best-effort patch based on traceback"


def _try_auto_fix(category: str, exc: Exception) -> bool:
    """Attempt automatic fixes.  Returns True if a fix was applied."""
    if category == "import_dependency":
        module = str(exc).split("'")[1] if "'" in str(exc) else None
        if module:
            result = subprocess.run(
                [sys.executable, "-m", "pip", "install", module],
                capture_output=True, text=True, timeout=120,
            )
            return result.returncode == 0
    return False


def execute_with_retry(
    func: Callable[..., Any],
    *args: Any,
    **kwargs: Any,
) -> tuple[bool, Any, list[AttemptRecord]]:
    """Execute *func* up to MAX_RETRIES times, auto-fixing where possible.

    Returns (success, result_or_None, attempt_history).
    """
    history: list[AttemptRecord] = []

    for attempt_num in range(1, MAX_RETRIES + 1):
        try:
            result = func(*args, **kwargs)
            history.append(AttemptRecord(attempt=attempt_num))
            return True, result, history
        except Exception as exc:
            category, fix_desc = _classify_error(exc)
            record = AttemptRecord(
                attempt=attempt_num,
                error_type=type(exc).__name__,
                error_message=str(exc)[:500],
                fix_applied=None,
            )

            # Try auto-fix before next attempt
            if attempt_num < MAX_RETRIES:
                fixed = _try_auto_fix(category, exc)
                record.fix_applied = fix_desc if fixed else f"Attempted: {fix_desc} (may not have resolved)"
            else:
                record.fix_applied = None

            history.append(record)

    return False, None, history


def build_error_response(history: list[AttemptRecord]) -> ErrorResponse:
    """Build a structured error response from the attempt history."""
    last = history[-1] if history else None
    root_cause = last.error_message if last else "Unknown error"
    return ErrorResponse(
        status="error",
        attempts=len(history),
        history=history,
        root_cause=root_cause or "",
        suggestion="Check the error details above and adjust your query or file data.",
    )
