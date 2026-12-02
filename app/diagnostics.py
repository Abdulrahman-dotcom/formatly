"""Privacy-aware server diagnostics for document processing failures."""
from __future__ import annotations

import logging
from html import unescape
from io import BytesIO
from pathlib import Path
import re
import traceback
from zipfile import BadZipFile, ZipFile
import xml.etree.ElementTree as ET

from app.errors import FormatError


def _document_strings(path: str | Path) -> set[str]:
    """Collect text values from Word XML so accidental echoes can be redacted."""
    values: set[str] = set()
    try:
        with ZipFile(path) as archive:
            for name in archive.namelist():
                if not (name.startswith("word/") and name.endswith(".xml")):
                    continue
                try:
                    data = archive.read(name)
                    # Also scan markup text if malformed XML prevents parsing.
                    raw_text = data.decode("utf-8", errors="ignore")
                    for match in re.findall(r">([^<>]+)<", raw_text):
                        value = unescape(match).strip()
                        if value:
                            values.add(value)
                            values.update(token for token in re.findall(r"\w{4,}", value))
                    for match in re.findall(r"<(?:\w+:)?(?:t|delText|instrText)\b[^>]*>([^<]*)", raw_text):
                        value = unescape(match).strip()
                        if value:
                            values.add(value)
                            values.update(token for token in re.findall(r"\w{4,}", value))
                    for _, element in ET.iterparse(BytesIO(data), events=("end",)):
                        if element.tag.rsplit("}", 1)[-1] in {"t", "delText", "instrText"}:
                            value = (element.text or "").strip()
                            if value:
                                values.add(value)
                                values.update(token for token in re.findall(r"\w{4,}", value))
                        element.clear()
                except (ET.ParseError, OSError):
                    continue
    except (OSError, BadZipFile):
        pass
    return values


def _redact(value: str, path: str | Path, sensitive_values=()) -> str:
    result = str(value)
    source = Path(path)
    for secret in {str(source), str(source.resolve()), source.name, *[str(item) for item in sensitive_values if item]}:
        if secret:
            result = re.sub(re.escape(secret), "[redacted]", result, flags=re.IGNORECASE)
    for secret in sorted(_document_strings(source), key=len, reverse=True):
        if len(secret) >= 4:
            result = re.sub(re.escape(secret), "[document text]", result, flags=re.IGNORECASE)
        elif secret:
            result = re.sub(rf"(?<!\w){re.escape(secret)}(?!\w)",
                            "[document text]", result, flags=re.IGNORECASE)
    return result


def log_job_exception(logger: logging.Logger, *, stage: str, job_id: str,
                       file_size: int, path: str | Path, exc: BaseException,
                       sensitive_values=()) -> None:
    """Log stage, exception and complete sanitized traceback, never user text."""
    rendered = "".join(traceback.format_exception(type(exc), exc, exc.__traceback__))
    safe_traceback = _redact(rendered, path, sensitive_values)
    root_exception = exc
    while isinstance(root_exception, FormatError) and root_exception.__cause__ is not None:
        root_exception = root_exception.__cause__
    safe_message = _redact(str(root_exception), path, sensitive_values)
    logger.error(
        "Document job failed stage=%s exception_class=%s exception_message=%s job_id=%s file_size=%s\n%s",
        stage, type(root_exception).__name__, safe_message, job_id, file_size, safe_traceback,
    )
