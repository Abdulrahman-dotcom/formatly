"""LibreOffice-backed PDF conversion without shell invocation."""
from __future__ import annotations

import os
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
from urllib.parse import quote

from app.config import settings


FRIENDLY_MESSAGE = "PDF export needs LibreOffice installed. Word output is still available."


class PdfExportError(RuntimeError):
    def __init__(self, message: str = FRIENDLY_MESSAGE):
        super().__init__(message)


def find_soffice() -> str | None:
    configured = settings.soffice_path or os.getenv("SOFFICE_PATH")
    if configured:
        return configured if Path(configured).is_file() else None
    for command in ("soffice", "soffice.exe"):
        found = shutil.which(command)
        if found:
            return found
    candidates = [
        Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
        Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
        Path("/usr/bin/soffice"), Path("/usr/local/bin/soffice"),
        Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
    ]
    return next((str(path) for path in candidates if path.is_file()), None)


def pdf_page_count(path: str | Path) -> int:
    data = Path(path).read_bytes()
    return len(re.findall(rb"/Type\s*/Page\b", data))


def export_pdf(docx_path: str | Path, job_folder: str | Path,
               *, timeout_seconds: int | None = None) -> tuple[Path, int]:
    source = Path(docx_path)
    folder = Path(job_folder)
    folder.mkdir(parents=True, exist_ok=True)
    executable = find_soffice()
    if not executable:
        raise PdfExportError()
    try:
        profile = Path(tempfile.mkdtemp(prefix="formatly-lo-profile-", dir=folder))
    except OSError as exc:
        raise PdfExportError() from exc
    profile_url = "file:///" + quote(profile.resolve().as_posix().lstrip("/"), safe="/:@")
    target = folder / f"{source.stem}.pdf"
    try:
        try:
            completed = subprocess.run(
                [executable, "--headless", "--norestore", f"-env:UserInstallation={profile_url}",
                 "--convert-to", "pdf", "--outdir", str(folder), str(source)],
                capture_output=True, check=False, timeout=(timeout_seconds or settings.pdf_export_timeout_seconds),
            )
        except subprocess.TimeoutExpired as exc:
            raise PdfExportError("PDF export timed out. Word output is still available.") from exc
        except OSError as exc:
            raise PdfExportError("LibreOffice could not be started. Word output is still available.") from exc
        if completed.returncode != 0 or not target.is_file():
            raise PdfExportError("PDF export failed. Word output is still available.")
        try:
            pages = pdf_page_count(target)
        except OSError as exc:
            raise PdfExportError("PDF export failed. Word output is still available.") from exc
        if pages < 1:
            raise PdfExportError("PDF export failed. Word output is still available.")
        return target, pages
    finally:
        shutil.rmtree(profile, ignore_errors=True)
