"""FastAPI upload, formatting, and download API."""
from __future__ import annotations

import asyncio
from contextlib import asynccontextmanager, suppress
import logging
import time
from datetime import datetime, timezone
from pathlib import Path
import shutil
import tempfile
from zipfile import BadZipFile, ZipFile

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.exceptions import RequestValidationError
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles
from starlette.concurrency import run_in_threadpool

from app.analysis.reader import read_document
from app.config import settings
from app.errors import FormatError, safe_stage
from app.export.docx_export import safe_display_name
from app.export.pdf_export import find_soffice
from app.jobs import (cleanup_all_jobs, cleanup_expired_jobs, create_job, delete_job, display_filename,
                      job_folder, public_result, write_result)
from app.pipeline import PipelineError, normalize_outputs, run_job
from app.diagnostics import log_job_exception
from app.formatting.front_matter import FrontMatterDetails
from pydantic import ValidationError
from app.template_loader import TemplateLoadError, list_templates, load_template

logger = logging.getLogger("formatly.api")
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
STARTED_AT = datetime.now(timezone.utc).isoformat()
STARTED_MONOTONIC = time.monotonic()


def _memory_snapshot() -> dict[str, float | None]:
    """Return Linux resident and peak resident memory, or None off Linux."""
    snapshot: dict[str, float | None] = {"memory_mb": None, "memory_hwm_mb": None}
    try:
        for line in Path("/proc/self/status").read_text(encoding="ascii").splitlines():
            if line.startswith(("VmRSS:", "VmHWM:")):
                key, raw, *_ = line.split()
                field = "memory_mb" if key == "VmRSS:" else "memory_hwm_mb"
                snapshot[field] = round(int(raw) / 1024, 1)
    except (OSError, ValueError, IndexError):
        return {"memory_mb": None, "memory_hwm_mb": None}
    return snapshot


def _error(code: str, message: str, status: int, *, stage: str | None = None,
           reference: str | None = None) -> JSONResponse:
    error = {"code": code, "message": message}
    if stage is not None:
        error["stage"] = safe_stage(stage)
    if reference is not None:
        error["reference"] = reference
    return JSONResponse(status_code=status, content={"error": error})


async def _cleanup_loop():
    interval = float(settings.cleanup_interval_hours) * 3600
    while True:
        await asyncio.sleep(interval)
        try:
            await run_in_threadpool(cleanup_expired_jobs)
        except Exception:
            logger.exception("Job cleanup failed")


@asynccontextmanager
async def lifespan(application: FastAPI):
    await run_in_threadpool(cleanup_all_jobs)
    application.state.pdf_available = find_soffice() is not None
    application.state.job_semaphore = asyncio.Semaphore(settings.max_concurrent_jobs)
    task = asyncio.create_task(_cleanup_loop())
    try:
        yield
    finally:
        task.cancel()
        with suppress(asyncio.CancelledError):
            await task


app = FastAPI(title="Formatly API", version=settings.version, lifespan=lifespan)


def configure_cors(application: FastAPI, origins: list[str] | None = None) -> None:
    allowed = settings.allowed_origins if origins is None else origins
    if allowed:
        application.add_middleware(CORSMiddleware, allow_origins=allowed,
                                   allow_credentials=False,
                                   allow_methods=["GET", "POST", "DELETE", "OPTIONS"],
                                   allow_headers=["Content-Type"],
                                   expose_headers=["Content-Disposition"])


configure_cors(app)


@app.middleware("http")
async def security_headers(request, call_next):
    response = await call_next(request)
    response.headers["X-Content-Type-Options"] = "nosniff"
    return response


@app.exception_handler(RequestValidationError)
async def request_validation_error(request, exc):
    return _error("validation_error", "Please check the request fields and try again.", 422)


@app.exception_handler(HTTPException)
async def http_error(request, exc: HTTPException):
    error_details = {
        404: ("not_found", "The requested item could not be found."),
        413: ("file_too_large", "The uploaded file is too large."),
        415: ("unsupported_file", "Upload a valid .docx Word document."),
        405: ("method_not_allowed", "That action is not available for this endpoint."),
    }
    code, message = error_details.get(
        exc.status_code, ("request_error", "The request could not be completed."))
    return _error(code, message, exc.status_code)


@app.exception_handler(Exception)
async def unexpected_error(request, exc):
    logger.exception("Unhandled API error")
    return _error("internal_error", "The request could not be completed. Please try again.", 500)


@app.get("/api/health")
async def health():
    memory = _memory_snapshot()
    return {"status": "ok", "pdf_available": getattr(app.state, "pdf_available", False),
            "version": settings.version, "uptime_seconds": round(time.monotonic() - STARTED_MONOTONIC, 1),
            "started_at": STARTED_AT, **memory}


@app.get("/api/templates")
async def templates():
    return [item.model_dump() for item in list_templates()]


@app.post("/api/jobs", status_code=201)
async def create_job_endpoint(
    file: UploadFile | None = File(default=None),
    template_id: str = Form(default="general-academic"),
    outputs: list[str] = Form(default=[]),
    cover_mode: str = Form(default="keep"),
    toc_mode: str = Form(default="generate"),
    title: str | None = Form(default=None, max_length=300),
    author: str | None = Form(default=None, max_length=200),
    matric_number: str | None = Form(default=None, max_length=200),
    department: str | None = Form(default=None, max_length=200),
    faculty: str | None = Form(default=None, max_length=200),
    institution: str | None = Form(default=None, max_length=200),
    degree: str | None = Form(default=None, max_length=200),
    supervisor: str | None = Form(default=None, max_length=200),
    month_year: str | None = Form(default=None, max_length=200),
):
    # Keep the validation order stable so callers get a useful first error.
    if file is None:
        return _error("missing_file", "Choose a .docx file to upload.", 422)
    if cover_mode not in {"keep", "generate"}:
        await file.close()
        return _error("validation_error", "cover_mode must be 'keep' or 'generate'.", 422)
    if toc_mode not in {"keep", "generate"}:
        await file.close()
        return _error("validation_error", "toc_mode must be 'keep' or 'generate'.", 422)
    try:
        details = FrontMatterDetails(title=title, author=author, matric_number=matric_number,
                                     department=department, faculty=faculty, institution=institution,
                                     degree=degree, supervisor=supervisor, month_year=month_year)
    except ValidationError as exc:
        await file.close()
        message = "; ".join(f"{'.'.join(str(part) for part in error['loc'])}: {error['msg']}"
                             for error in exc.errors(include_url=False))
        return _error("validation_error", message or "Please check the front matter details.", 422)
    provided_fields = [name for name, value in details.model_dump().items() if value]
    if cover_mode == "generate":
        logger.info("Front matter generation requested; provided fields: %s", ", ".join(provided_fields))
    raw_basename = (file.filename or "document.docx").replace("\\", "/").rsplit("/", 1)[-1]
    has_docx_extension = Path(raw_basename).suffix.casefold() == ".docx"
    content_type = (file.content_type or "").split(";", 1)[0].strip().casefold()
    accepted_types = {DOCX_MIME, "application/zip", "application/octet-stream"}
    if not has_docx_extension or content_type not in accepted_types:
        await file.close()
        return _error("unsupported_file", "Upload a valid .docx Word document.", 415)

    storage = Path(settings.storage_dir)
    storage.mkdir(parents=True, exist_ok=True)
    upload_temp_dir = storage / "uploads"
    upload_temp_dir.mkdir(parents=True, exist_ok=True)
    temp_path: Path | None = None
    size = 0
    max_bytes = settings.max_upload_mb * 1024 * 1024
    try:
        with tempfile.NamedTemporaryFile(prefix="formatly-upload-", suffix=".docx", dir=upload_temp_dir, delete=False) as temp:
            temp_path = Path(temp.name)
            while True:
                chunk = await file.read(1024 * 1024)
                if not chunk:
                    break
                size += len(chunk)
                if size > max_bytes:
                    return _error("file_too_large", f"The upload must be {settings.max_upload_mb} MB or smaller.", 413)
                temp.write(chunk)
        if size == 0:
            return _error("empty_file", "The uploaded .docx file is empty.", 400)
        try:
            with ZipFile(temp_path) as archive:
                if "word/document.xml" not in archive.namelist():
                    return _error("unsupported_file", "This file is not a valid Word .docx document.", 415)
        except (BadZipFile, OSError):
            return _error("unsupported_file", "This file is not a valid Word .docx document.", 415)

        try:
            load_template(template_id)
        except TemplateLoadError:
            return _error("unknown_template", "That template could not be found. Choose an available template.", 404)
        try:
            requested = normalize_outputs(outputs)
        except PipelineError as exc:
            return _error("unknown_outputs", str(exc), 422)
        job_id, folder = create_job()
        try:
            read_document(temp_path)
        except Exception as exc:
            log_job_exception(logger, stage="read", job_id=job_id, file_size=size,
                              path=temp_path, exc=exc)
            delete_job(job_id)
            return _error(
                "invalid_docx",
                "This file could not be opened as a Word document. It may be empty, damaged, or password-protected.",
                422, stage="read", reference=job_id,
            )
        original_name = safe_display_name(file.filename or "document.docx")
        input_path = folder / "input.docx"
        try:
            shutil.move(str(temp_path), str(input_path))
        except Exception as exc:
            log_job_exception(logger, stage="read", job_id=job_id, file_size=size,
                              path=temp_path, exc=exc, sensitive_values=(original_name,))
            delete_job(job_id)
            return _error("processing_failed", "We could not format this document. Please check the file and try again.", 500,
                          stage="read", reference=job_id)
        temp_path = None
        semaphore = getattr(app.state, "job_semaphore", None)
        if semaphore is None:
            semaphore = asyncio.Semaphore(settings.max_concurrent_jobs)
        try:
            async with semaphore:
                result = await run_in_threadpool(run_job, input_path, template_id, requested,
                                                 original_name=original_name, cover_mode=cover_mode,
                                                 details=details if cover_mode == "generate" else None,
                                                 toc_mode=toc_mode, job_id=job_id, file_size=size)
        except FormatError as exc:
            delete_job(job_id)
            message = "We could not format this document. Please check the file and try again."
            return _error("processing_failed", message, 422,
                          stage=exc.stage, reference=job_id)
        except Exception as exc:
            log_job_exception(logger, stage="format", job_id=job_id, file_size=size,
                              path=input_path, exc=exc)
            delete_job(job_id)
            return _error("processing_failed", "We could not format this document. Please check the file and try again.", 500,
                          stage="format", reference=job_id)

        try:
            record = {
                "original_name": original_name,
                "template_id": template_id,
                "outputs": requested,
                "status": "done",
                "report": result.report,
                "downloads": {},
            }
            if "docx" in requested or ("pdf" in requested and not result.pdf_path):
                record["downloads"]["docx"] = f"/api/jobs/{job_id}/download/docx"
            if result.pdf_path and result.pdf_path.is_file():
                record["downloads"]["pdf"] = f"/api/jobs/{job_id}/download/pdf"
            record["id"] = job_id
            record["job_id"] = job_id
            write_result(job_id, record)
            return JSONResponse(status_code=201, content=record)
        except Exception as exc:
            log_job_exception(logger, stage="format", job_id=job_id, file_size=size,
                              path=input_path, exc=exc,
                              sensitive_values=(original_name,))
            delete_job(job_id)
            return _error("processing_failed", "We could not format this document. Please check the file and try again.", 500,
                          stage="format", reference=job_id)
    finally:
        await file.close()
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)


@app.get("/api/jobs/{job_id}")
async def get_job_endpoint(job_id: str):
    record = public_result(job_id)
    if record is None:
        return _error("job_not_found", "This job was not found or has expired.", 404)
    return record


@app.get("/api/jobs/{job_id}/download/{output}")
async def download_job_endpoint(job_id: str, output: str):
    if output not in {"docx", "pdf"}:
        return _error("output_not_found", "That output is not available.", 404)
    record = public_result(job_id)
    folder = job_folder(job_id)
    if record is None or folder is None:
        return _error("job_not_found", "This job was not found or has expired.", 404)
    if output not in record.get("downloads", {}):
        return _error("output_not_found", "That output was not produced for this job.", 404)
    file_path = next((p for p in folder.glob(f"*-formatted.{output}") if p.is_file()), None)
    if file_path is None:
        return _error("output_not_found", "That output is no longer available.", 404)
    media_type = DOCX_MIME if output == "docx" else "application/pdf"
    return FileResponse(file_path, media_type=media_type,
                        filename=display_filename(record.get("original_name", "document.docx"), output))


@app.delete("/api/jobs/{job_id}", status_code=204)
async def delete_job_endpoint(job_id: str):
    if not delete_job(job_id):
        return _error("job_not_found", "This job was not found or has expired.", 404)
    return Response(status_code=204)


frontend_index = Path(__file__).resolve().parents[1] / "frontend" / "index.html"
if frontend_index.is_file() and frontend_index.stat().st_size > 0:
    app.mount("/", StaticFiles(directory=frontend_index.parent, html=True), name="frontend")
else:
    @app.get("/")
    async def root():
        return {"name": "Formatly API", "docs": "/docs"}
