"""File storage and metadata persistence service."""

from __future__ import annotations

import json
import os
import re
import shutil
import uuid
from pathlib import Path

import openpyxl

from app.config import METADATA_FILE, UPLOAD_DIR
from app.models.schemas import FileMetadata


def _sanitize_filename(name: str) -> str:
    """Remove potentially dangerous characters from a filename."""
    name = os.path.basename(name)
    name = re.sub(r'[^\w\s\-.]', '_', name)
    return name.strip()


def _load_store() -> dict[str, dict]:
    if METADATA_FILE.exists():
        with open(METADATA_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}


def _save_store(store: dict[str, dict]) -> None:
    with open(METADATA_FILE, "w", encoding="utf-8") as f:
        json.dump(store, f, indent=2, ensure_ascii=False)


def save_uploaded_file(filename: str, source_path: Path) -> FileMetadata:
    """Save an uploaded file to disk and extract metadata."""
    safe_name = _sanitize_filename(filename)
    file_id = str(uuid.uuid4())
    stored_name = f"{file_id}_{safe_name}"
    stored_path = UPLOAD_DIR / stored_name
    shutil.move(str(source_path), str(stored_path))

    try:
        # Extract sheet-level metadata
        wb = openpyxl.load_workbook(stored_path, read_only=True, data_only=True)
        try:
            sheet_names = wb.sheetnames
            row_counts: dict[str, int] = {}
            column_counts: dict[str, int] = {}
            column_names: dict[str, list[str]] = {}
            for sn in sheet_names:
                ws = wb[sn]
                row_counts[sn] = ws.max_row or 0
                column_counts[sn] = ws.max_column or 0
                header_row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
                column_names[sn] = [str(c).strip() for c in header_row if c is not None]
        finally:
            wb.close()

        meta = FileMetadata(
            file_id=file_id,
            original_filename=safe_name,
            stored_path=str(stored_path.relative_to(UPLOAD_DIR.parent.parent)),
            file_size_bytes=stored_path.stat().st_size,
            sheet_names=sheet_names,
            row_counts=row_counts,
            column_counts=column_counts,
            column_names=column_names,
        )

        store = _load_store()
        store[file_id] = meta.model_dump()
        _save_store(store)
        return meta
    except Exception:
        stored_path.unlink(missing_ok=True)
        raise


def get_all_metadata() -> list[FileMetadata]:
    store = _load_store()
    return [FileMetadata(**v) for v in store.values()]


def get_metadata(file_id: str) -> FileMetadata | None:
    store = _load_store()
    entry = store.get(file_id)
    return FileMetadata(**entry) if entry else None


def delete_file(file_id: str) -> bool:
    store = _load_store()
    entry = store.pop(file_id, None)
    if entry is None:
        return False
    path = Path(entry["stored_path"])
    # Resolve relative to project root
    abs_path = UPLOAD_DIR.parent.parent / path
    if abs_path.exists():
        abs_path.unlink()
    _save_store(store)
    return True


def resolve_file_path(file_id: str) -> Path | None:
    """Return the absolute path to an uploaded file."""
    meta = get_metadata(file_id)
    if meta is None:
        return None
    abs_path = UPLOAD_DIR.parent.parent / meta.stored_path
    return abs_path if abs_path.exists() else None
