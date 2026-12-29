"""FastAPI application — Data Validation Service."""

import logging
import traceback
from pathlib import Path

from fastapi import FastAPI, Request
from fastapi.responses import HTMLResponse, JSONResponse
from fastapi.staticfiles import StaticFiles

from app.routers import eda, match, pgload, query, tracker, upload
from app.routers import rules as rules_router

TEMPLATES_DIR = Path(__file__).resolve().parent / "templates"

logging.basicConfig(level=logging.DEBUG)
logger = logging.getLogger(__name__)

app = FastAPI(
    title="Data Validation API",
    description="Upload Excel files, compare preload vs postload sheet-by-sheet, "
                "and get results as JSON + Excel with automatic error recovery.",
    version="1.0.0",
)

app.include_router(upload.router)
app.include_router(query.router)
app.include_router(rules_router.router)
app.include_router(eda.router)
app.include_router(pgload.router)
app.include_router(match.router)
app.include_router(tracker.router)

# Serve the output files so the frontend can download Excel reports
app.mount("/data", StaticFiles(directory=Path(__file__).resolve().parent.parent / "data"), name="data")


@app.get("/", response_class=HTMLResponse)
async def index():
    return (TEMPLATES_DIR / "index.html").read_text(encoding="utf-8")


@app.get("/sap-rules", response_class=HTMLResponse)
async def sap_rules_page():
    return (TEMPLATES_DIR / "sap_rules.html").read_text(encoding="utf-8")


@app.get("/validate", response_class=HTMLResponse)
async def validate_page():
    return (TEMPLATES_DIR / "validate.html").read_text(encoding="utf-8")


@app.get("/data-profiling", response_class=HTMLResponse)
async def data_profiling_page():
    return (TEMPLATES_DIR / "eda.html").read_text(encoding="utf-8")


@app.get("/normalize", response_class=HTMLResponse)
async def normalize_page():
    return (TEMPLATES_DIR / "normalize.html").read_text(encoding="utf-8")


@app.get("/cross-match", response_class=HTMLResponse)
async def cross_match_page():
    return (TEMPLATES_DIR / "cross_match.html").read_text(encoding="utf-8")


@app.get("/data-tracker", response_class=HTMLResponse)
async def data_tracker_page():
    return (TEMPLATES_DIR / "data_tracker.html").read_text(encoding="utf-8")


@app.get("/excel-to-postgres", response_class=HTMLResponse)
async def excel_to_postgres_page():
    return (TEMPLATES_DIR / "pgload.html").read_text(encoding="utf-8")


@app.exception_handler(Exception)
async def global_exception_handler(request: Request, exc: Exception):
    tb = traceback.format_exc()
    logger.error(f"Unhandled exception on {request.url}:\n{tb}")
    return JSONResponse(
        status_code=500,
        content={"status": "error", "message": str(exc), "traceback": tb},
    )


@app.get("/health")
async def health():
    return JSONResponse(content={"status": "ok"})
