"""Upload router — handles file upload, listing, and deletion."""

from __future__ import annotations

from fastapi import APIRouter, HTTPException, UploadFile
from fastapi.responses import JSONResponse

from app.config import ALLOWED_EXTENSIONS, MAX_UPLOAD_BYTES
from app.models.schemas import FileListResponse, FileMetadata, GenericResponse, UploadResponse
from app.services.storage import delete_file, get_all_metadata, get_metadata, save_uploaded_file

router = APIRouter(prefix="/files", tags=["Upload"])


@router.post("/upload", response_model=UploadResponse)
async def upload_files(files: list[UploadFile]):
    """Upload one or more Excel files."""
    results: list[FileMetadata] = []

    for file in files:
        # Validate extension
        ext = "." + (file.filename or "").rsplit(".", 1)[-1].lower()
        if ext not in ALLOWED_EXTENSIONS:
            raise HTTPException(
                status_code=422,
                detail=f"File '{file.filename}' has unsupported extension '{ext}'. Allowed: {ALLOWED_EXTENSIONS}",
            )

        content = await file.read()

        # Validate size
        if len(content) > MAX_UPLOAD_BYTES:
            raise HTTPException(
                status_code=413,
                detail=f"File '{file.filename}' exceeds {MAX_UPLOAD_BYTES // (1024*1024)} MB limit.",
            )

        meta = save_uploaded_file(file.filename or "unknown.xlsx", content)
        results.append(meta)

    data = results[0] if len(results) == 1 else results
    return UploadResponse(data=data)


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
