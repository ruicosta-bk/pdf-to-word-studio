"""FastAPI application for PDF to Word Studio (Hybrid Fast + AI OMML Converter)."""

from __future__ import annotations

import asyncio
import logging
import shutil
import uuid
from contextlib import asynccontextmanager
from datetime import datetime, timezone
from pathlib import Path
from typing import Optional
from urllib.parse import quote

import pymupdf
from fastapi import FastAPI, File, Form, Header, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse
from fastapi.staticfiles import StaticFiles

from backend.config import get_settings
from backend.converters.ai_converter import convert_ai
from backend.converters.fast_converter import convert_fast
from backend.models import (
    AIProvider,
    ConversionMode,
    HealthResponse,
    JobState,
    JobStatus,
    JobStatusResponse,
)
from backend.security import (
    SlidingWindowRateLimiter,
    parse_page_range,
    sanitize_filename,
    validate_llm_base_url,
    validate_pdf_bytes,
)

logger = logging.getLogger("pdf_to_word_studio")
logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")

PROJECT_ROOT = Path(__file__).resolve().parent.parent
FRONTEND_DIR = PROJECT_ROOT / "frontend"

DEFAULT_MODELS = {
    AIProvider.GEMINI: "gemini-2.5-flash",
    AIProvider.OPENAI: "gpt-4o-mini",
}
ALLOWED_FONTS = {"Times New Roman", "Calibri", "Arial", "Cambria", "Georgia"}

jobs: dict[str, JobState] = {}
rate_limiter = SlidingWindowRateLimiter(max_requests=get_settings().rate_limit_per_minute, window_seconds=60)


def _job_dir(job_id: str) -> Path:
    return Path(get_settings().temp_dir) / job_id


def _cleanup_expired_jobs() -> None:
    settings = get_settings()
    now = datetime.now(timezone.utc)
    expired = [
        jid
        for jid, state in list(jobs.items())
        if (now - state.created_at).total_seconds() > settings.job_ttl_seconds
    ]
    for jid in expired:
        jobs.pop(jid, None)
        shutil.rmtree(_job_dir(jid), ignore_errors=True)


async def _periodic_cleanup() -> None:
    while True:
        await asyncio.sleep(60)
        _cleanup_expired_jobs()


@asynccontextmanager
async def lifespan(_app: FastAPI):
    Path(get_settings().temp_dir).mkdir(parents=True, exist_ok=True)
    sweeper = asyncio.create_task(_periodic_cleanup())
    try:
        yield
    finally:
        sweeper.cancel()
        try:
            await sweeper
        except asyncio.CancelledError:
            pass


app = FastAPI(
    title="PDF to Word Studio",
    description="Hybrid PDF to Word (.docx) converter: Fast local mode + AI Academic mode with native Word OMML equations.",
    version="1.0.0",
    lifespan=lifespan,
)


@app.middleware("http")
async def security_headers_middleware(request: Request, call_next):
    response = await call_next(request)
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["X-Frame-Options"] = "DENY"
    response.headers["Referrer-Policy"] = "no-referrer"
    return response


if FRONTEND_DIR.exists():
    app.mount("/static", StaticFiles(directory=str(FRONTEND_DIR)), name="static")


@app.get("/", response_class=HTMLResponse)
async def serve_ui():
    index_file = FRONTEND_DIR / "index.html"
    if not index_file.exists():
        raise HTTPException(status_code=404, detail="Frontend UI not found.")
    return HTMLResponse(index_file.read_text(encoding="utf-8"))


@app.get("/api/health", response_model=HealthResponse)
async def health_check():
    settings = get_settings()
    return HealthResponse(
        status="ok",
        engines={"fast": True, "ai": True},
        server_keys={
            "gemini": bool(settings.gemini_api_key.strip()),
            "openai": bool(settings.openai_api_key.strip()),
        },
        limits={
            "max_file_size_mb": settings.max_file_size_mb,
            "max_pages": settings.max_pages,
            "job_ttl_seconds": settings.job_ttl_seconds,
        },
    )


async def _run_conversion_job(
    job_id: str,
    pdf_path: Path,
    docx_path: Path,
    work_dir: Path,
    mode: ConversionMode,
    page_indices: list[int],
    provider: AIProvider,
    api_key: str,
    model: str,
    base_url: Optional[str],
    font_name: str,
    preserve_page_breaks: bool,
) -> None:
    state = jobs.get(job_id)
    if state is None:
        return

    def update_progress(pct: int, msg: str) -> None:
        state.progress = max(0, min(100, pct))
        state.message = msg

    state.status = JobStatus.PROCESSING
    state.progress = 5
    state.message = "Starting conversion..."

    try:
        if mode == ConversionMode.FAST:
            stats = await convert_fast(pdf_path, docx_path, page_indices, on_progress=update_progress)
        else:
            stats = await convert_ai(
                pdf_path,
                docx_path,
                work_dir,
                page_indices,
                provider=provider,
                api_key=api_key,
                model=model,
                base_url=base_url,
                font_name=font_name,
                preserve_page_breaks=preserve_page_breaks,
                concurrency=get_settings().ai_concurrency,
                on_progress=update_progress,
            )

        if not docx_path.exists():
            raise RuntimeError("Conversion completed but output Word file was not produced.")

        state.stats = stats
        state.progress = 100
        state.status = JobStatus.DONE
        state.message = "Ready to download"
    except Exception as exc:
        logger.exception("Job %s failed (%s mode)", job_id, mode.value)
        state.status = JobStatus.ERROR
        # Expose safe actionable messages for known validation/provider errors; hide stack traces
        state.error = str(exc) if isinstance(exc, (ValueError, RuntimeError)) else "Conversion failed unexpectedly."
        state.message = "Conversion failed"
    finally:
        # Remove uploaded PDF promptly after processing (keep only output docx until TTL)
        pdf_path.unlink(missing_ok=True)
        shutil.rmtree(work_dir / "crops", ignore_errors=True)


@app.post("/api/convert", response_model=JobStatusResponse, status_code=202)
async def submit_conversion(
    request: Request,
    file: UploadFile = File(...),
    mode: ConversionMode = Form(ConversionMode.FAST),
    provider: AIProvider = Form(AIProvider.GEMINI),
    model: Optional[str] = Form(None),
    base_url: Optional[str] = Form(None),
    page_range: Optional[str] = Form(None),
    font_name: str = Form("Times New Roman"),
    preserve_page_breaks: bool = Form(False),
    x_api_key: Optional[str] = Header(default=None, alias="X-API-Key"),
):
    settings = get_settings()
    client_ip = request.client.host if request.client else "unknown"
    if not rate_limiter.check(client_ip):
        raise HTTPException(status_code=429, detail="Too many requests. Please wait a minute before trying again.")

    raw_bytes = await file.read()
    try:
        validate_pdf_bytes(raw_bytes, file.filename or "", settings.max_file_size_bytes)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc

    # Inspect PDF integrity & page count
    try:
        pdf_doc = pymupdf.open(stream=raw_bytes, filetype="pdf")
        total_pages = len(pdf_doc)
        pdf_doc.close()
    except Exception as exc:
        raise HTTPException(status_code=400, detail="Could not read PDF file. It may be corrupted or encrypted.") from exc

    try:
        page_indices = parse_page_range(page_range, total_pages, settings.max_pages)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc

    # Resolve AI credentials & endpoint (never log api_key)
    resolved_key = ""
    resolved_model = (model or "").strip() or DEFAULT_MODELS[provider]
    resolved_base_url: Optional[str] = None
    if mode == ConversionMode.AI:
        resolved_key = (x_api_key or "").strip()
        if not resolved_key:
            resolved_key = (
                settings.gemini_api_key.strip()
                if provider == AIProvider.GEMINI
                else settings.openai_api_key.strip()
            )
        if not resolved_key:
            raise HTTPException(
                status_code=400,
                detail=f"AI Mode requires an API key for {provider.value}. Provide it in the X-API-Key header or configure server .env.",
            )
        if provider == AIProvider.OPENAI:
            try:
                resolved_base_url = validate_llm_base_url(base_url, allow_local=settings.allow_local_llm_url)
            except ValueError as exc:
                raise HTTPException(status_code=400, detail=str(exc)) from exc

    safe_font = font_name if font_name in ALLOWED_FONTS else "Times New Roman"
    output_filename = sanitize_filename(file.filename or "document.pdf")
    job_id = uuid.uuid4().hex
    work_dir = _job_dir(job_id)
    work_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = work_dir / "input.pdf"
    docx_path = work_dir / "output.docx"
    pdf_path.write_bytes(raw_bytes)

    state = JobState(
        job_id=job_id,
        status=JobStatus.QUEUED,
        progress=0,
        message="Queued",
        mode=mode,
        original_filename=file.filename or "document.pdf",
        output_filename=output_filename,
    )
    state.stats.total_pages = len(page_indices)
    jobs[job_id] = state

    asyncio.create_task(
        _run_conversion_job(
            job_id=job_id,
            pdf_path=pdf_path,
            docx_path=docx_path,
            work_dir=work_dir,
            mode=mode,
            page_indices=page_indices,
            provider=provider,
            api_key=resolved_key,
            model=resolved_model,
            base_url=resolved_base_url,
            font_name=safe_font,
            preserve_page_breaks=preserve_page_breaks,
        )
    )
    return _to_status_response(state)


def _to_status_response(state: JobState) -> JobStatusResponse:
    return JobStatusResponse(
        job_id=state.job_id,
        status=state.status,
        progress=state.progress,
        message=state.message,
        mode=state.mode,
        output_filename=state.output_filename,
        stats=state.stats,
        error=state.error,
        warnings=state.warnings,
        download_url=f"/api/jobs/{state.job_id}/download" if state.status == JobStatus.DONE else None,
    )


@app.get("/api/jobs/{job_id}", response_model=JobStatusResponse)
async def get_job_status(job_id: str):
    state = jobs.get(job_id)
    if state is None:
        raise HTTPException(status_code=404, detail="Conversion job not found or expired.")
    return _to_status_response(state)


@app.get("/api/jobs/{job_id}/download")
async def download_result(job_id: str):
    state = jobs.get(job_id)
    if state is None:
        raise HTTPException(status_code=404, detail="Conversion job not found or expired.")
    if state.status != JobStatus.DONE:
        raise HTTPException(status_code=409, detail="Converted file is not ready yet.")
    docx_path = _job_dir(job_id) / "output.docx"
    if not docx_path.exists():
        raise HTTPException(status_code=404, detail="Converted file has expired.")

    ascii_fallback = state.output_filename.encode("ascii", "ignore").decode("ascii") or "converted.docx"
    utf8_encoded = quote(state.output_filename)
    headers = {
        "Content-Disposition": f'attachment; filename="{ascii_fallback}"; filename*=UTF-8\'\'{utf8_encoded}'
    }
    return FileResponse(
        path=str(docx_path),
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers=headers,
    )
