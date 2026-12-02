"""LibreOffice-backed PDF conversion with persistent, isolated profiles."""
from __future__ import annotations

import argparse
from dataclasses import asdict, dataclass
import logging
import os
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
import threading
import time

from pypdf import PdfReader
from pypdf.generic import ContentStream

from app.config import settings


logger = logging.getLogger("formatly.pdf_export")
FRIENDLY_MESSAGE = "PDF export needs LibreOffice installed. Word output is still available."
_PROFILE_LOCK = threading.Lock()


@dataclass
class PdfExportDiagnostics:
    return_code: int | None
    timed_out: bool
    stdout_tail: list[str]
    stderr_tail: list[str]
    command_line: str
    elapsed_seconds: float
    output_exists: bool
    output_size_bytes: int
    attempts: int = 1


@dataclass
class PdfExportResult:
    pdf_path: Path
    page_count: int | None
    diagnostics: PdfExportDiagnostics

    def __iter__(self):
        # Keep the existing ``pdf_path, page_count = export_pdf(...)`` interface.
        yield self.pdf_path
        yield self.page_count


class PdfExportError(RuntimeError):
    """Friendly conversion failure with server/CLI-only diagnostic fields."""

    def __init__(self, message: str = FRIENDLY_MESSAGE, *,
                 diagnostics: PdfExportDiagnostics | None = None,
                 cause: BaseException | None = None):
        super().__init__(message)
        self.diagnostics = diagnostics or PdfExportDiagnostics(
            return_code=None, timed_out=False, stdout_tail=[], stderr_tail=[],
            command_line="soffice --headless --norestore --convert-to pdf",
            elapsed_seconds=0.0, output_exists=False, output_size_bytes=0,
        )
        self.return_code = self.diagnostics.return_code
        self.timed_out = self.diagnostics.timed_out
        self.stdout_tail = self.diagnostics.stdout_tail
        self.stderr_tail = self.diagnostics.stderr_tail
        self.command_line = self.diagnostics.command_line
        self.elapsed_seconds = self.diagnostics.elapsed_seconds
        self.output_exists = self.diagnostics.output_exists
        self.output_size_bytes = self.diagnostics.output_size_bytes
        self.cause = cause

    def diagnostic_dict(self) -> dict:
        details = asdict(self.diagnostics)
        details["cause_type"] = type(self.cause).__name__ if self.cause else None
        details["cause_message"] = _safe_cause_message(self.cause)
        return details


def find_soffice() -> str | None:
    def usable(path: str | Path) -> bool:
        candidate = Path(path)
        return candidate.is_file() and os.access(candidate, os.X_OK)

    configured = settings.soffice_path or os.getenv("SOFFICE_PATH")
    if configured:
        return configured if usable(configured) else None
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
    return next((str(path) for path in candidates if usable(path)), None)


def _process_memory_mb() -> dict[str, float] | None:
    """Read Linux resident and peak resident memory for server-side diagnostics."""
    try:
        values = {}
        for line in Path("/proc/self/status").read_text(encoding="ascii").splitlines():
            if line.startswith(("VmRSS:", "VmHWM:")):
                key, raw, *_ = line.split()
                values[key.rstrip(":").lower() + "_mb"] = round(int(raw) / 1024, 1)
        return values or None
    except (OSError, ValueError, IndexError):
        return None


def pdf_page_count(path: str | Path) -> int:
    data = Path(path).read_bytes()
    return len(re.findall(rb"/Type\s*/Page\b", data))


def _draws_image(content, resources, reader, visited: set[int]) -> bool:
    if content is None:
        return False
    resources = resources.get_object() if hasattr(resources, "get_object") else resources
    for operands, operator in content.operations:
        if operator == b"INLINE IMAGE":
            return True
        if operator != b"Do" or not operands:
            continue
        xobjects = resources.get("/XObject", {}) if resources else {}
        xobject = xobjects.get(operands[0]) if xobjects else None
        if xobject is None:
            continue
        xobject = xobject.get_object() if hasattr(xobject, "get_object") else xobject
        identity = id(xobject)
        if identity in visited:
            continue
        visited.add(identity)
        subtype = xobject.get("/Subtype")
        if subtype == "/Image":
            return True
        if subtype == "/Form":
            form_resources = xobject.get("/Resources") or resources
            form_content = ContentStream(xobject, reader)
            if _draws_image(form_content, form_resources, reader, visited):
                return True
    return False


def inspect_pdf_quality(path: str | Path) -> dict[str, int]:
    """Count pages with neither extractable content nor a drawn image."""
    reader = PdfReader(str(path))
    blank_pages = 0
    for page in reader.pages:
        text = (page.extract_text() or "").strip()
        if re.fullmatch(r"(?:\d+|[ivxlcdm]+)", text, re.I):
            text = ""
        content = page.get_contents()
        if not text and not _draws_image(content, page.get("/Resources"), reader, set()):
            blank_pages += 1
    return {"page_count": len(reader.pages), "blank_page_count": blank_pages}


def _count_drawn_images(content, resources, reader, active_forms: set[int]) -> int:
    if content is None:
        return 0
    resources = resources.get_object() if hasattr(resources, "get_object") else resources
    count = 0
    for operands, operator in content.operations:
        if operator == b"INLINE IMAGE":
            count += 1
            continue
        if operator != b"Do" or not operands:
            continue
        xobjects = resources.get("/XObject", {}) if resources else {}
        xobject = xobjects.get(operands[0]) if xobjects else None
        if xobject is None:
            continue
        xobject = xobject.get_object() if hasattr(xobject, "get_object") else xobject
        subtype = xobject.get("/Subtype")
        if subtype == "/Image":
            count += 1
        elif subtype == "/Form" and id(xobject) not in active_forms:
            form_resources = xobject.get("/Resources") or resources
            count += _count_drawn_images(
                ContentStream(xobject, reader), form_resources, reader,
                active_forms | {id(xobject)},
            )
    return count


def pdf_drawn_image_count(path: str | Path) -> int:
    """Count invoked image XObjects, ignoring unused image resources."""
    reader = PdfReader(str(path))
    return sum(_count_drawn_images(page.get_contents(), page.get("/Resources"),
                                   reader, set())
               for page in reader.pages)


def _tail(value: bytes | str | None) -> list[str]:
    if value is None:
        return []
    text = value.decode("utf-8", errors="replace") if isinstance(value, bytes) else str(value)
    return text.splitlines()[-20:]


def _safe_cause_message(cause: BaseException | None) -> str | None:
    if cause is None:
        return None
    if isinstance(cause, subprocess.TimeoutExpired):
        return "LibreOffice exceeded the configured timeout."
    if isinstance(cause, subprocess.CalledProcessError):
        return f"LibreOffice exited with code {cause.returncode}."
    if isinstance(cause, OSError):
        return cause.strerror or (str(cause.args[0]) if cause.args else type(cause).__name__)
    return str(cause)


def _safe_command_line(executable: str) -> str:
    # Do not expose document text, original names, or machine-specific paths.
    executable_name = Path(executable).name or "soffice"
    return (f"{executable_name} --headless --norestore "
            "-env:UserInstallation=<profile-uri> --convert-to pdf "
            "--outdir <output-folder> <input.docx>")


def _profile_uri(profile: Path) -> str:
    return profile.resolve().as_uri()


def _create_profile(*, force_temporary: bool = False) -> tuple[Path, bool]:
    """Return (profile path, is temporary); normal conversions reuse one profile."""
    if not force_temporary:
        persistent = Path(settings.storage_dir) / ".lo-profile"
        try:
            persistent.parent.mkdir(parents=True, exist_ok=True)
            persistent.mkdir(parents=True, exist_ok=True)
            return persistent.resolve(), False
        except OSError as exc:
            logger.warning("Persistent LibreOffice profile unavailable; using a temporary profile: %s", exc)
    try:
        temporary = Path(tempfile.mkdtemp(prefix="formatly-lo-profile-"))
    except OSError as exc:
        raise PdfExportError("LibreOffice could not prepare a PDF profile. Word output is still available.",
                             cause=exc) from exc
    return temporary.resolve(), True


def _remove_profile(profile: Path) -> bool:
    """Retry profile removal; cleanup problems never turn a successful export into failure."""
    for attempt in range(settings.lo_profile_cleanup_retries):
        try:
            shutil.rmtree(profile)
            return True
        except FileNotFoundError:
            return True
        except Exception as exc:
            if attempt + 1 < settings.lo_profile_cleanup_retries:
                time.sleep(settings.lo_profile_cleanup_delay_seconds)
    logger.warning("Could not remove LibreOffice profile folder after %s attempts: %s",
                   settings.lo_profile_cleanup_retries, profile)
    return False


def _snapshot(return_code: int | None, timed_out: bool, stdout, stderr,
              command_line: str, started: float, output: Path,
              attempts: int) -> PdfExportDiagnostics:
    try:
        exists = output.is_file()
        size = output.stat().st_size if exists else 0
    except OSError:
        size, exists = 0, False
    return PdfExportDiagnostics(
        return_code=return_code, timed_out=timed_out,
        stdout_tail=_tail(stdout), stderr_tail=_tail(stderr),
        command_line=command_line, elapsed_seconds=round(time.perf_counter() - started, 3),
        output_exists=exists, output_size_bytes=size, attempts=attempts,
    )


def _log_diagnostics(label: str, diagnostics: PdfExportDiagnostics,
                     cause: BaseException | None = None) -> None:
    details = asdict(diagnostics)
    # Full process output and arbitrary exception messages can contain uploaded
    # filenames or snippets echoed by LibreOffice. Keep those in local CLI
    # diagnostics, but omit them from server logs.
    details["stdout_tail"] = []
    details["stderr_tail"] = []
    details["cause_type"] = type(cause).__name__ if cause else None
    details["cause_message"] = (_safe_cause_message(cause)
                                if isinstance(cause, (OSError, subprocess.TimeoutExpired,
                                                      subprocess.CalledProcessError))
                                else ("Operation failed." if cause else None))
    logger.warning("%s: %r", label, details)


def export_pdf(docx_path: str | Path, job_folder: str | Path,
               *, timeout_seconds: int | None = None) -> PdfExportResult:
    source = Path(docx_path)
    folder = Path(job_folder)
    folder.mkdir(parents=True, exist_ok=True)
    executable = find_soffice()
    target = folder / f"{source.stem}.pdf"
    if not executable:
        cause = FileNotFoundError("LibreOffice executable was not found")
        diagnostics = _snapshot(None, False, None, None,
                                _safe_command_line("soffice"),
                                time.perf_counter(), target, 0)
        error = PdfExportError(FRIENDLY_MESSAGE, diagnostics=diagnostics, cause=cause)
        _log_diagnostics("LibreOffice PDF export unavailable", diagnostics, cause)
        raise error from cause

    timeout = timeout_seconds if timeout_seconds is not None else settings.pdf_export_timeout_seconds
    command_line = _safe_command_line(executable)
    total_started = time.perf_counter()
    last_diagnostics: PdfExportDiagnostics | None = None
    last_cause: BaseException | None = None
    fallback_temporary = False

    # The shared persistent profile is protected across threads in this process.
    # The cleanup worker only scans storage/jobs, so it cannot remove this folder.
    with _PROFILE_LOCK:
        try:
            target.unlink(missing_ok=True)
        except OSError as exc:
            diagnostics = _snapshot(None, False, None, None, command_line,
                                    total_started, target, 0)
            error = PdfExportError("PDF export failed. Word output is still available.",
                                   diagnostics=diagnostics, cause=exc)
            _log_diagnostics("Could not clear an earlier PDF before conversion", diagnostics, exc)
            raise error from exc
        try:
            profile, temporary_profile = _create_profile()
        except PdfExportError as exc:
            cause = exc.__cause__ or exc.cause or exc
            diagnostics = _snapshot(None, False, None, None, command_line,
                                    total_started, target, 0)
            error = PdfExportError(str(exc), diagnostics=diagnostics, cause=cause)
            _log_diagnostics("LibreOffice could not prepare a profile", diagnostics, cause)
            raise error from cause
        fallback_temporary = temporary_profile
        attempts_allowed = settings.pdf_conversion_retries + 1
        for attempt in range(1, attempts_allowed + 1):
            started = time.perf_counter()
            return_code = None
            stdout = stderr = None
            timed_out = False
            cause: BaseException | None = None
            memory_before = _process_memory_mb()
            memory_logged = False
            try:
                completed = subprocess.run(
                    [executable, "--headless", "--norestore",
                     f"-env:UserInstallation={_profile_uri(profile)}",
                     "--convert-to", "pdf", "--outdir", str(folder), str(source)],
                    capture_output=True, check=False, timeout=timeout,
                )
                return_code = completed.returncode
                stdout, stderr = completed.stdout, completed.stderr
                memory_after = _process_memory_mb()
                logger.info("PDF conversion server memory: before=%s after=%s",
                            memory_before, memory_after)
                memory_logged = True
                exists = target.is_file()
                size = target.stat().st_size if exists else 0
                if return_code in (-9, 137):
                    cause = subprocess.CalledProcessError(return_code, command_line,
                                                          output=stdout, stderr=stderr)
                elif exists and size > 0:
                    try:
                        pages = pdf_page_count(target)
                    except OSError as exc:
                        pages = None
                        logger.warning("PDF exists but page count could not be read: %s",
                                       exc.strerror or type(exc).__name__)
                    if pages == 0:
                        pages = None
                        logger.warning("PDF exists but page count was not detected.")
                    diagnostics = _snapshot(return_code, False, stdout, stderr,
                                            command_line, total_started, target, attempt)
                    if return_code not in (0, None):
                        _log_diagnostics("LibreOffice produced a PDF with a nonzero exit code", diagnostics)
                    if temporary_profile:
                        _remove_profile(profile)
                    return PdfExportResult(target, pages, diagnostics)
                elif return_code not in (0, None):
                    cause = subprocess.CalledProcessError(return_code, command_line,
                                                          output=stdout, stderr=stderr)
                elif exists:
                    cause = ValueError("LibreOffice created an empty PDF")
                else:
                    cause = FileNotFoundError("LibreOffice did not create the expected PDF")
            except subprocess.TimeoutExpired as exc:
                timed_out = True
                stdout, stderr = exc.stdout, exc.stderr
                cause = exc
            except OSError as exc:
                cause = exc
            except Exception as exc:
                cause = exc
            if not memory_logged:
                memory_after = _process_memory_mb()
                logger.info("PDF conversion server memory: before=%s after=%s",
                            memory_before, memory_after)

            diagnostics = _snapshot(return_code, timed_out, stdout, stderr,
                                    command_line, total_started, target, attempt)
            last_diagnostics, last_cause = diagnostics, cause
            _log_diagnostics(f"LibreOffice conversion attempt {attempt} failed", diagnostics, cause)
            if target.exists():
                try:
                    target.unlink()
                except OSError as exc:
                    logger.warning("Could not remove partial PDF before retry: %s",
                                   exc.strerror or type(exc).__name__)
            removed = _remove_profile(profile)
            if attempt < attempts_allowed:
                try:
                    profile, temporary_profile = _create_profile(
                        force_temporary=(fallback_temporary or not removed))
                except PdfExportError as exc:
                    cause = exc.__cause__ or exc.cause or exc
                    diagnostics.elapsed_seconds = round(time.perf_counter() - total_started, 3)
                    error = PdfExportError(str(exc), diagnostics=diagnostics, cause=cause)
                    _log_diagnostics("LibreOffice could not prepare a retry profile", diagnostics, cause)
                    raise error from cause
                fallback_temporary = temporary_profile

        assert last_diagnostics is not None
        if last_diagnostics.return_code in (-9, 137):
            message = "The server ran out of memory making the PDF. Your Word file is ready."
        else:
            message = ("PDF export timed out. Word output is still available."
                       if last_diagnostics.timed_out else
                       "PDF export failed. Word output is still available.")
        error = PdfExportError(message, diagnostics=last_diagnostics, cause=last_cause)
        raise error from last_cause


def _print_diagnostics(diagnostics: PdfExportDiagnostics,
                       cause: BaseException | None = None) -> None:
    print(f"return_code: {diagnostics.return_code}")
    print(f"timed_out: {diagnostics.timed_out}")
    print("stdout_tail:")
    for line in diagnostics.stdout_tail:
        print(line)
    print("stderr_tail:")
    for line in diagnostics.stderr_tail:
        print(line)
    print(f"command_line: {diagnostics.command_line}")
    print(f"elapsed_seconds: {diagnostics.elapsed_seconds}")
    print(f"output_exists: {diagnostics.output_exists}")
    print(f"output_size_bytes: {diagnostics.output_size_bytes}")
    print(f"attempts: {diagnostics.attempts}")
    if cause is not None:
        print(f"cause_type: {type(cause).__name__}")
        print(f"cause_message: {_safe_cause_message(cause)}")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Diagnose a real LibreOffice DOCX-to-PDF conversion")
    parser.add_argument("document", type=Path, help="path to a .docx file")
    args = parser.parse_args(argv)
    source = args.document
    if not source.is_file() or source.suffix.casefold() != ".docx":
        print("Choose an existing .docx file.")
        return 2
    storage = Path(settings.storage_dir)
    storage.mkdir(parents=True, exist_ok=True)
    try:
        with tempfile.TemporaryDirectory(prefix="formatly-pdf-diagnostic-", dir=storage) as temporary:
            folder = Path(temporary)
            diagnostic_input = folder / "input.docx"
            shutil.copy2(source, diagnostic_input)
            try:
                result = export_pdf(diagnostic_input, folder)
            except PdfExportError as exc:
                print(f"error: {exc}")
                _print_diagnostics(exc.diagnostics, exc.cause)
                return 1
            _print_diagnostics(result.diagnostics)
            print(f"pdf_size_bytes: {result.pdf_path.stat().st_size}")
            print(f"pdf_page_count: {result.page_count}")
            return 0
    except OSError as exc:
        print(f"diagnostic_setup_error: {type(exc).__name__}: {exc}")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
