"""Temporary on-disk job storage and retention cleanup."""
from __future__ import annotations

import json
from pathlib import Path
import re
import shutil
import time
from uuid import uuid4

from app.config import settings
from app.export.docx_export import safe_display_name

_JOB_ID = re.compile(r"^[0-9a-f]{32}$")


def _root() -> Path:
    root = Path(settings.jobs_dir).resolve()
    root.mkdir(parents=True, exist_ok=True)
    return root


def create_job() -> tuple[str, Path]:
    job_id = uuid4().hex
    folder = _root() / job_id
    folder.mkdir()
    return job_id, folder


def job_folder(job_id: str) -> Path | None:
    if not _JOB_ID.fullmatch(job_id):
        return None
    root = _root()
    folder = (root / job_id).resolve()
    if folder.parent != root or not folder.is_dir():
        return None
    return folder


def write_result(job_id: str, record: dict) -> None:
    folder = job_folder(job_id)
    if folder is None:
        raise FileNotFoundError("Job not found.")
    path = folder / "result.json"
    path.write_text(json.dumps(record, ensure_ascii=False, indent=2), encoding="utf-8")


def read_result(job_id: str) -> dict | None:
    folder = job_folder(job_id)
    if folder is None:
        return None
    try:
        value = json.loads((folder / "result.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    if not isinstance(value, dict):
        return None
    return value


def delete_job(job_id: str) -> bool:
    folder = job_folder(job_id)
    if folder is None:
        return False
    shutil.rmtree(folder)
    return True


def cleanup_expired_jobs(*, now: float | None = None) -> int:
    root = _root()
    current = time.time() if now is None else now
    retention_seconds = float(settings.job_retention_hours) * 3600
    removed = 0
    for folder in root.iterdir():
        try:
            if (not folder.is_symlink() and folder.is_dir()
                    and current - folder.stat().st_mtime >= retention_seconds):
                shutil.rmtree(folder)
                removed += 1
        except FileNotFoundError:
            continue
    return removed


def cleanup_all_jobs() -> int:
    """Remove every stored job at startup without touching sibling storage data."""
    root = _root()
    removed = 0
    for entry in root.iterdir():
        try:
            if entry.is_symlink():
                entry.unlink()
            elif entry.is_dir():
                shutil.rmtree(entry)
            else:
                entry.unlink()
            removed += 1
        except FileNotFoundError:
            continue
    return removed


def expire_if_needed(job_id: str) -> bool:
    folder = job_folder(job_id)
    if folder is None:
        return True
    age = time.time() - folder.stat().st_mtime
    if age >= float(settings.job_retention_hours) * 3600:
        shutil.rmtree(folder, ignore_errors=True)
        return True
    return False


def public_result(job_id: str) -> dict | None:
    if expire_if_needed(job_id):
        return None
    record = read_result(job_id)
    if record is None:
        return None
    record["id"] = job_id
    record["job_id"] = job_id
    return record


def display_filename(original_name: str, extension: str) -> str:
    clean = safe_display_name(original_name)
    return f"{Path(clean).stem}-formatted.{extension}"
