"""Upload router — handles file upload, listing, and deletion."""

from __future__ import annotations

import json
import logging
import re
import shutil
import time
import uuid
from pathlib import Path

from fastapi import APIRouter, File, Form, HTTPException, UploadFile
from fastapi.responses import JSONResponse

from app.config import ALLOWED_EXTENSIONS, UPLOAD_CHUNK_DIR
from app.models.schemas import (
    FileListResponse,
    FileMetadata,
    GenericResponse,
    UploadChunkCompleteRequest,
    UploadResponse,
)
from app.services.storage import delete_file, get_all_metadata, get_metadata, save_uploaded_file

router = APIRouter(prefix="/files", tags=["Upload"])
logger = logging.getLogger(__name__)

_UPLOAD_CHUNK_BYTES = 8 * 1024 * 1024
_MAX_UPLOAD_CHUNKS = 100_000
_UPLOAD_CHUNK_RETENTION_SECONDS = 24 * 60 * 60
_UPLOAD_ID_PATTERN = re.compile(r"^[0-9a-f]{32}$")


def _validate_upload_id(upload_id: str) -> Path:
    if not _UPLOAD_ID_PATTERN.fullmatch(upload_id):
        raise HTTPException(status_code=400, detail="Invalid upload ID.")
    return UPLOAD_CHUNK_DIR / upload_id


def _validate_upload_details(filename: str, total_chunks: int) -> None:
    ext = _filename_suffix(filename)
    if ext not in ALLOWED_EXTENSIONS:
        raise HTTPException(
            status_code=422,
            detail=f"Unsupported extension '{ext}'. Allowed: {ALLOWED_EXTENSIONS}",
        )
    if not filename.strip():
        raise HTTPException(status_code=400, detail="Filename is required.")
    if not 1 <= total_chunks <= _MAX_UPLOAD_CHUNKS:
        raise HTTPException(status_code=400, detail="Invalid chunk count.")


def _filename_suffix(filename: str) -> str:
    return Path(filename.replace("\\", "/")).suffix.lower()


def _cleanup_stale_uploads() -> None:
    cutoff = time.time() - _UPLOAD_CHUNK_RETENTION_SECONDS
    for session_dir in UPLOAD_CHUNK_DIR.iterdir():
        if session_dir.is_dir() and not session_dir.is_symlink() and session_dir.stat().st_mtime < cutoff:
            shutil.rmtree(session_dir)


async def _write_upload(file: UploadFile, destination: Path, max_bytes: int | None = None) -> int:
    size = 0
    with destination.open("wb") as target:
        while True:
            content = await file.read(1024 * 1024)
            if not content:
                break
            size += len(content)
            if max_bytes is not None and size > max_bytes:
                raise HTTPException(status_code=413, detail="Upload chunk exceeds 8 MB.")
            target.write(content)
    return size


@router.post("/upload", response_model=UploadResponse)
async def upload_files(files: list[UploadFile]):
    """Upload one or more Excel files directly; the browser uses the chunked endpoints."""
    results: list[FileMetadata] = []

    for file in files:
        filename = file.filename or "unknown.xlsx"
        _validate_upload_details(filename, 1)
        temp_path = UPLOAD_CHUNK_DIR / f"{uuid.uuid4().hex}.tmp"
        try:
            await _write_upload(file, temp_path)
            results.append(save_uploaded_file(filename, temp_path))
        finally:
            temp_path.unlink(missing_ok=True)

    data = results[0] if len(results) == 1 else results
    return UploadResponse(data=data)


@router.post("/upload/chunk")
async def upload_file_chunk(
    chunk: UploadFile = File(...),
    upload_id: str = Form(...),
    filename: str = Form(...),
    chunk_index: int = Form(...),
    total_chunks: int = Form(...),
) -> JSONResponse:
    """Receive one 8 MiB-or-smaller part of a larger Excel file."""
    session_dir = _validate_upload_id(upload_id)
    _validate_upload_details(filename, total_chunks)
    if not 0 <= chunk_index < total_chunks:
        raise HTTPException(status_code=400, detail="Invalid chunk index.")

    _cleanup_stale_uploads()
    session_dir.mkdir(parents=True, exist_ok=True)
    manifest_path = session_dir / "manifest.json"
    manifest = {"filename": filename, "total_chunks": total_chunks}
    if manifest_path.exists():
        if json.loads(manifest_path.read_text(encoding="utf-8")) != manifest:
            raise HTTPException(status_code=409, detail="Upload details do not match the existing upload.")
    else:
        manifest_path.write_text(json.dumps(manifest), encoding="utf-8")

    temp_path = session_dir / f"{uuid.uuid4().hex}.tmp"
    chunk_path = session_dir / f"{chunk_index:08d}.part"
    try:
        chunk_size = await _write_upload(chunk, temp_path, _UPLOAD_CHUNK_BYTES)
        if chunk_size == 0:
            raise HTTPException(status_code=400, detail="Upload chunk cannot be empty.")
        temp_path.replace(chunk_path)
    finally:
        temp_path.unlink(missing_ok=True)

    return JSONResponse({"status": "success", "chunk_index": chunk_index})


@router.post("/upload/complete", response_model=UploadResponse)
async def complete_file_upload(request: UploadChunkCompleteRequest) -> UploadResponse:
    """Join all received chunks on disk and store the completed Excel file."""
    session_dir = _validate_upload_id(request.upload_id)
    filename = request.filename
    total_chunks = request.total_chunks
    _validate_upload_details(filename, total_chunks)

    manifest_path = session_dir / "manifest.json"
    if not manifest_path.is_file():
        raise HTTPException(status_code=404, detail="Upload session not found.")
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    if manifest != {"filename": filename, "total_chunks": total_chunks}:
        raise HTTPException(status_code=409, detail="Upload details do not match the existing upload.")

    chunks = [session_dir / f"{index:08d}.part" for index in range(total_chunks)]
    missing = [str(index) for index, chunk_path in enumerate(chunks) if not chunk_path.is_file()]
    if missing:
        raise HTTPException(status_code=400, detail=f"Upload is missing chunks: {', '.join(missing[:20])}.")

    assembled_path = session_dir / f"assembled{_filename_suffix(filename)}"
    try:
        with assembled_path.open("wb") as assembled:
            for chunk_path in chunks:
                with chunk_path.open("rb") as part:
                    shutil.copyfileobj(part, assembled, length=1024 * 1024)

        metadata = save_uploaded_file(filename, assembled_path)
        try:
            shutil.rmtree(session_dir)
        except OSError:
            logger.warning("Stored upload %s, but could not remove its temporary chunks.", request.upload_id, exc_info=True)
        return UploadResponse(data=metadata)
    except Exception:
        assembled_path.unlink(missing_ok=True)
        raise


@router.get("/", response_model=FileListResponse)
async def list_files():
    """List all uploaded files and their metadata."""
    return FileListResponse(data=get_all_metadata())


@router.get("/{file_id}", response_model=GenericResponse)
async def get_file(file_id: str):
    """Get metadata for a specific file."""
    meta = get_metadata(file_id)
    if meta is None:
        raise HTTPException(status_code=404, detail="File not found")
    return GenericResponse(status="success", data=meta.model_dump())


@router.delete("/{file_id}", response_model=GenericResponse)
async def remove_file(file_id: str):
    """Delete a file and its metadata."""
    if not delete_file(file_id):
        raise HTTPException(status_code=404, detail="File not found")
    return GenericResponse(status="success", message="File deleted")
