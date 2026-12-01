"""Safe naming and copying for formatted Word documents."""
from __future__ import annotations

import re
import shutil
import time
import unicodedata
from pathlib import Path, PureWindowsPath

from app.config import settings


def safe_display_name(name: str, *, limit: int | None = None) -> str:
    """Return a path-free, Windows-safe display/file name."""
    value = str(name or "document")
    value = PureWindowsPath(value.replace("/", "\\")).name
    value = "".join(ch for ch in value if unicodedata.category(ch) != "Cc").strip()
    value = re.sub(r'[<>:"/\\|?*]', "_", value).rstrip(" .")
    if not value:
        value = "document.docx"
    if not value.casefold().endswith(".docx"):
        value += ".docx"
    stem = value[:-5].strip(" .") or "document"
    maximum = settings.max_display_name_length if limit is None else max(16, limit)
    stem = stem[:max(1, maximum - 5)].rstrip(" .") or "document"
    return f"{stem}.docx"


def export_docx(formatted_path: str | Path, job_folder: str | Path,
                original_name: str) -> Path:
    source = Path(formatted_path)
    folder = Path(job_folder)
    folder.mkdir(parents=True, exist_ok=True)
    display_name = safe_display_name(original_name)
    target = folder / f"{Path(display_name).stem}-formatted.docx"
    last_error: OSError | None = None
    for attempt in range(2):
        try:
            shutil.copy2(source, target)
            return target
        except PermissionError as exc:
            last_error = exc
            if attempt == 0:
                time.sleep(0.15)
    raise OSError("The Word file is open in another program. Close it and try again.") from last_error
