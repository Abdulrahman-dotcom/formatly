"""Environment-backed application settings."""
from __future__ import annotations

import os
from dataclasses import dataclass, field
from pathlib import Path

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:  # pragma: no cover - dotenv is a declared dependency
    pass


def _int(name: str, default: int, minimum: int = 0) -> int:
    try:
        return max(minimum, int(os.getenv(name, str(default))))
    except ValueError:
        return default


def _float(name: str, default: float, minimum: float = 0.0) -> float:
    try:
        return max(minimum, float(os.getenv(name, str(default))))
    except ValueError:
        return default


def _bool(name: str, default: bool) -> bool:
    value = os.getenv(name)
    if value is None:
        return default
    normalized = value.strip().casefold()
    if normalized in {"1", "true", "yes", "on"}:
        return True
    if normalized in {"0", "false", "no", "off"}:
        return False
    return default


def _origins() -> list[str]:
    value = os.getenv("ALLOWED_ORIGINS", "").strip()
    if value == "*":
        return ["*"]
    return [origin.strip() for origin in value.split(",")
            if origin.strip() and origin.strip() != "*"]


@dataclass
class Settings:
    storage_dir: Path = field(default_factory=lambda: Path(os.getenv(
        "STORAGE_DIR", Path(__file__).resolve().parents[1] / "storage")))
    port: int = field(default_factory=lambda: _int("PORT", 8000, 1))
    max_upload_mb: int = field(default_factory=lambda: _int("MAX_UPLOAD_MB", 25, 1))
    max_display_name_length: int = field(default_factory=lambda: _int("MAX_DISPLAY_NAME_LENGTH", 120, 16))
    max_concurrent_jobs: int = field(default_factory=lambda: _int("MAX_CONCURRENT_JOBS", 2, 1))
    job_retention_hours: float = field(default_factory=lambda: _float("JOB_RETENTION_HOURS", 24, 0))
    cleanup_interval_hours: float = field(default_factory=lambda: _float("CLEANUP_INTERVAL_HOURS", 1, 0.01))
    pdf_export_timeout_seconds: int = field(default_factory=lambda: _int("PDF_EXPORT_TIMEOUT_SECONDS", 120, 1))
    toc_page_numbers: str = field(default_factory=lambda: (
        os.getenv("TOC_PAGE_NUMBERS", "auto").strip().casefold()
        if os.getenv("TOC_PAGE_NUMBERS", "auto").strip().casefold() in {"auto", "off"}
        else "auto"))
    toc_pass_timeout_seconds: int = field(default_factory=lambda: _int("TOC_PASS_TIMEOUT_SECONDS", 120, 1))
    release_gate: str = field(default_factory=lambda: (
        os.getenv("RELEASE_GATE", "integrity").strip().casefold()
        if os.getenv("RELEASE_GATE", "integrity").strip().casefold() in {"integrity", "off"}
        else "integrity"))
    quality_compare_original_pdf: bool = field(default_factory=lambda: _bool(
        "QUALITY_COMPARE_ORIGINAL_PDF", False))
    job_time_budget_seconds: int = field(default_factory=lambda: _int(
        "JOB_TIME_BUDGET_SECONDS", 120, 0))
    pdf_conversion_retries: int = field(default_factory=lambda: _int("PDF_CONVERSION_RETRIES", 1, 0))
    lo_profile_cleanup_retries: int = field(default_factory=lambda: _int("LO_PROFILE_CLEANUP_RETRIES", 3, 1))
    lo_profile_cleanup_delay_seconds: float = field(default_factory=lambda: _float("LO_PROFILE_CLEANUP_DELAY_SECONDS", 0.25, 0))
    soffice_path: str | None = field(default_factory=lambda: os.getenv("SOFFICE_PATH") or None)
    allowed_origins: list[str] = field(default_factory=lambda: _origins())
    version: str = field(default_factory=lambda: os.getenv("FORMATLY_VERSION", "0.1.0"))

    @property
    def jobs_dir(self) -> Path:
        return Path(self.storage_dir) / "jobs"


settings = Settings()
