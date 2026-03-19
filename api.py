"""
api.py — FastAPI server for the Mirror-Image Document Translator.
Verbose request logging, thread pool, session management.
"""

import os
import time
import asyncio
import base64
import logging
import traceback
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import Dict

import uvicorn
from fastapi import FastAPI, UploadFile, File, HTTPException, Query, Request
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from fastapi.middleware.cors import CORSMiddleware
from starlette.responses import HTMLResponse

from main import (
    TranslationJob,
    create_session,
    cleanup_session,
    session_dir,
    MAX_FILE_SIZE_MB,
    BHASHINI_BASE_URL,
    LLM_BASE_URL,
    LLM_MODEL,
    OCR_MODEL,
    ENABLE_OCR,
)

logger = logging.getLogger("doc_translator")

# ---------------------------------------------------------------------------
# App setup
# ---------------------------------------------------------------------------
app = FastAPI(title="Mirror-Image Document Translator", version="2.0.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# In-memory job registry
jobs: Dict[str, TranslationJob] = {}

MAX_WORKERS = int(os.getenv("MAX_WORKERS", "4"))
executor = ThreadPoolExecutor(max_workers=MAX_WORKERS)

SESSION_EXPIRY = int(os.getenv("SESSION_EXPIRY_SECONDS", "3600"))
MAX_SESSIONS = int(os.getenv("MAX_SESSIONS", "20"))

STATIC_DIR = Path(__file__).parent / "static"
STATIC_DIR.mkdir(exist_ok=True)


# ---------------------------------------------------------------------------
# Request logging middleware
# ---------------------------------------------------------------------------
@app.middleware("http")
async def log_requests(request: Request, call_next):
    # Skip noisy polling endpoint from logs
    if "/status/" in str(request.url):
        return await call_next(request)
    t0 = time.time()
    response = await call_next(request)
    elapsed = (time.time() - t0) * 1000
    logger.info("HTTP %s %s → %d (%.0fms)", request.method, request.url.path, response.status_code, elapsed)
    return response


# ---------------------------------------------------------------------------
# Session cleanup
# ---------------------------------------------------------------------------
def _cleanup_expired_sessions():
    now = time.time()
    expired = [sid for sid, job in list(jobs.items())
               if (now - job.created_at > SESSION_EXPIRY and job.status in ("done", "error", "cancelled"))
               or (now - job.created_at > SESSION_EXPIRY * 2)]
    for sid in expired:
        jobs.pop(sid, None)
        cleanup_session(sid)
    if expired:
        logger.info("Expired %d sessions", len(expired))


async def session_cleanup_loop():
    while True:
        await asyncio.sleep(300)
        _cleanup_expired_sessions()


@app.on_event("startup")
async def startup_event():
    asyncio.create_task(session_cleanup_loop())
    logger.info("Server ready — http://127.0.0.1:8000")


# ---------------------------------------------------------------------------
# Routes
# ---------------------------------------------------------------------------
@app.get("/", response_class=HTMLResponse)
async def index():
    index_file = STATIC_DIR / "index.html"
    if not index_file.exists():
        raise HTTPException(404, "index.html not found")
    return HTMLResponse(index_file.read_text(encoding="utf-8"))


@app.get("/health")
async def health():
    return {
        "status": "healthy",
        "active_sessions": len(jobs),
        "max_sessions": MAX_SESSIONS,
        "bhashini_url": BHASHINI_BASE_URL,
        "llm_url": LLM_BASE_URL,
        "llm_model": LLM_MODEL,
        "ocr_model": OCR_MODEL,
        "ocr_enabled": ENABLE_OCR,
        "max_file_size_mb": MAX_FILE_SIZE_MB,
    }


@app.get("/config")
async def config():
    return {
        "supported_types": [".docx", ".pdf", ".xlsx"],
        "max_file_size_mb": MAX_FILE_SIZE_MB,
        "export_formats": [".docx", ".pdf", ".xlsx"],
        "ocr_enabled": ENABLE_OCR,
    }


@app.post("/upload")
async def upload_file(file: UploadFile = File(...)):
    allowed = {".docx", ".pdf", ".xlsx"}
    ext = Path(file.filename).suffix.lower()
    if ext not in allowed:
        raise HTTPException(400, f"Unsupported: {ext}. Allowed: {', '.join(allowed)}")

    file_bytes = await file.read()
    if len(file_bytes) == 0:
        raise HTTPException(400, "Empty file")

    size_mb = len(file_bytes) / (1024 * 1024)
    if size_mb > MAX_FILE_SIZE_MB:
        raise HTTPException(400, f"File too large ({size_mb:.1f}MB). Max: {MAX_FILE_SIZE_MB}MB")

    _cleanup_expired_sessions()
    if len(jobs) >= MAX_SESSIONS:
        raise HTTPException(429, f"Server busy — max {MAX_SESSIONS} sessions")

    session_id = create_session()
    job = TranslationJob(session_id, file.filename, file_bytes)
    jobs[session_id] = job

    # Auto-start translation immediately
    def _run():
        try:
            job.run_pipeline()
        except Exception as exc:
            logger.error("Pipeline thread CRASH for %s:\n%s", session_id, traceback.format_exc())
            job.status = "error"
            job.error = str(exc)

    executor.submit(_run)
    logger.info("UPLOAD+TRANSLATE %s → session %s (%.1f MB)", file.filename, session_id, size_mb)

    return {
        "session_id": session_id,
        "filename": file.filename,
        "file_type": ext,
        "file_size_mb": round(size_mb, 2),
        "status": "started",
    }


@app.post("/translate/{session_id}")
async def translate(session_id: str):
    job = jobs.get(session_id)
    if not job:
        raise HTTPException(404, "Session not found")
    if job.status not in ("uploaded", "error"):
        return {"session_id": session_id, "status": job.status, "message": "Already processing or done"}

    if job.status == "error":
        job.error = None
        job.status = "uploaded"
        job.progress = 0.0
        job.cancelled = False

    def _run():
        try:
            job.run_pipeline()
        except Exception as exc:
            logger.error("Pipeline thread CRASH for %s:\n%s", session_id, traceback.format_exc())
            job.status = "error"
            job.error = str(exc)

    executor.submit(_run)
    logger.info("TRANSLATE started for session %s", session_id)

    return {"session_id": session_id, "status": "started", "message": "Pipeline started"}


@app.post("/cancel/{session_id}")
async def cancel(session_id: str):
    job = jobs.get(session_id)
    if not job:
        raise HTTPException(404, "Session not found")
    if job.status in ("done", "cancelled"):
        return {"session_id": session_id, "status": job.status, "message": "Already finished"}
    job.cancelled = True
    logger.info("CANCEL requested for session %s", session_id)
    return {"session_id": session_id, "status": "cancelling"}


@app.get("/status/{session_id}")
async def status(session_id: str):
    job = jobs.get(session_id)
    if not job:
        raise HTTPException(404, "Session not found")
    return job.to_dict()


@app.get("/preview/{session_id}/{doc_type}")
async def preview(session_id: str, doc_type: str, page: int = Query(0, ge=0)):
    job = jobs.get(session_id)
    if not job:
        raise HTTPException(404, "Session not found")

    try:
        if doc_type == "original":
            pages = job.get_original_previews()
        elif doc_type == "translated":
            if job.status != "done":
                raise HTTPException(400, "Not done yet")
            pages = job.get_translated_previews()
        else:
            raise HTTPException(400, "doc_type must be 'original' or 'translated'")

        if not pages:
            raise HTTPException(404, "No previews")
        page = min(page, len(pages) - 1)

        with open(pages[page], "rb") as f:
            img_b64 = base64.b64encode(f.read()).decode()
        return {"page": page, "total_pages": len(pages), "image": img_b64}
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(500, f"Preview failed: {exc}")


@app.get("/preview-all/{session_id}/{doc_type}")
async def preview_all(session_id: str, doc_type: str):
    job = jobs.get(session_id)
    if not job:
        raise HTTPException(404, "Session not found")

    try:
        if doc_type == "original":
            pages = job.get_original_previews()
        elif doc_type == "translated":
            if job.status != "done":
                raise HTTPException(400, "Not done yet")
            pages = job.get_translated_previews()
        else:
            raise HTTPException(400, "doc_type must be 'original' or 'translated'")

        results = []
        for p in pages:
            with open(p, "rb") as f:
                results.append(base64.b64encode(f.read()).decode())
        return {"total_pages": len(results), "images": results}
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(500, f"Preview failed: {exc}")


@app.get("/download/{session_id}")
async def download(session_id: str, format: str = Query(None)):
    job = jobs.get(session_id)
    if not job:
        raise HTTPException(404, "Session not found")
    if job.status != "done":
        raise HTTPException(400, "Not done yet")

    target_ext = format if format else job.ext
    if not target_ext.startswith("."):
        target_ext = f".{target_ext}"

    filepath = job.export_as(target_ext)
    if not filepath or not os.path.exists(filepath):
        raise HTTPException(500, "File not found")

    name = f"translated_{Path(job.original_filename).stem}{target_ext}"
    logger.info("DOWNLOAD %s → %s", session_id, name)
    return FileResponse(filepath, filename=name, media_type="application/octet-stream")


@app.delete("/session/{session_id}")
async def delete_session(session_id: str):
    jobs.pop(session_id, None)
    cleanup_session(session_id)
    return {"message": "Cleaned up", "session_id": session_id}


@app.post("/session/{session_id}/cleanup")
async def cleanup_session_post(session_id: str):
    jobs.pop(session_id, None)
    cleanup_session(session_id)
    return {"message": "Cleaned up", "session_id": session_id}


@app.get("/segments/{session_id}")
async def get_segments(session_id: str):
    job = jobs.get(session_id)
    if not job:
        raise HTTPException(404, "Session not found")
    return {
        "session_id": session_id,
        "segments": [
            {
                "index": i,
                "original": seg.get("text", ""),
                "translated": job.translations[i] if i < len(job.translations) else None,
                "type": seg.get("type", ""),
                "location": seg.get("location", ""),
            }
            for i, seg in enumerate(job.segments)
        ],
    }


app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")

if __name__ == "__main__":
    uvicorn.run(app, host="0.0.0.0", port=8000, reload=False)
