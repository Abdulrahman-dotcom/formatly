"""Structural integrity and release-gate checks for formatted documents."""
from __future__ import annotations

from dataclasses import dataclass, field
from hashlib import sha256
from pathlib import Path
from zipfile import BadZipFile, ZipFile

from docx import Document


@dataclass(frozen=True)
class IntegrityResult:
    passed: bool
    critical_failures: tuple[str, ...]
    warnings: tuple[str, ...]
    original_paragraph_count: int
    output_paragraph_count: int
    original_table_count: int
    output_table_count: int
    original_image_count: int
    output_image_count: int
    source_sha256: str
    output_sha256: str


@dataclass(frozen=True)
class ReleaseGateResult:
    passed: bool
    critical_failures: tuple[str, ...] = ()
    warnings: tuple[str, ...] = ()
    integrity: IntegrityResult | None = None
    pdf_page_count: int | None = None
    pdf_blank_page_count: int | None = None


def _sha256(path: Path) -> str:
    digest = sha256()
    with path.open("rb") as source:
        for chunk in iter(lambda: source.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _body_paragraph_text(document: Document) -> list[str]:
    texts: list[str] = []
    for paragraph in document.paragraphs:
        text = paragraph.text.strip()
        if text:
            texts.append(text)
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    text = paragraph.text.strip()
                    if text:
                        texts.append(text)
    return texts


def _table_text(document: Document) -> list[tuple[str, ...]]:
    return [
        tuple(
            paragraph.text.strip()
            for row in table.rows
            for cell in row.cells
            for paragraph in cell.paragraphs
            if paragraph.text.strip()
        )
        for table in document.tables
    ]


def _image_hashes(path: Path) -> tuple[str, ...]:
    hashes: list[str] = []
    try:
        with ZipFile(path) as archive:
            for name in sorted(archive.namelist()):
                if name.startswith("word/media/"):
                    hashes.append(sha256(archive.read(name)).hexdigest())
    except (BadZipFile, OSError):
        return ()
    return tuple(hashes)


def verify_integrity(source: str | Path, output: str | Path) -> IntegrityResult:
    """Check loss of original text, table structure, and image payloads."""
    source_path = Path(source)
    output_path = Path(output)
    source_hash = _sha256(source_path)
    output_hash = _sha256(output_path)
    if not output_path.is_file():
        return IntegrityResult(
            False, ("Formatted DOCX output is missing.",), (),
            0, 0, 0, 0, 0, 0, source_hash, output_hash,
        )

    try:
        original = Document(str(source_path))
        formatted = Document(str(output_path))
    except Exception as exc:
        return IntegrityResult(
            False, ("Formatted DOCX could not be opened.",),
            (f"Integrity parser limitation: {type(exc).__name__}.",),
            0, 0, 0, 0, 0, 0, source_hash, output_hash,
        )

    original_text = _body_paragraph_text(original)
    output_text = _body_paragraph_text(formatted)
    original_words = " ".join(original_text).split()
    output_words = " ".join(output_text).split()
    missing: list[str] = []
    output_index = 0
    for word in original_words:
        while output_index < len(output_words) and output_words[output_index] != word:
            output_index += 1
        if output_index >= len(output_words):
            missing.append(word)
            continue
        output_index += 1

    critical: list[str] = []
    warnings: list[str] = []
    if missing:
        critical.append(
            f"Critical content loss: {len(missing)} original paragraph/cell text item(s) "
            "could not be found in document order."
        )

    original_tables = _table_text(original)
    output_tables = _table_text(formatted)
    if len(output_tables) < len(original_tables):
        critical.append(
            f"Critical table loss: original tables={len(original_tables)}, "
            f"output tables={len(output_tables)}."
        )

    original_images = _image_hashes(source_path)
    output_images = _image_hashes(output_path)
    missing_images = []
    remaining = list(output_images)
    for image_hash in original_images:
        if image_hash in remaining:
            remaining.remove(image_hash)
        else:
            missing_images.append(image_hash)
    if missing_images:
        significant_loss = (
            len(original_images) <= 3
            or len(missing_images) > max(1, len(original_images) // 10)
        )
        if significant_loss:
            critical.append(
                f"Critical image loss: {len(missing_images)} original image payload(s) "
                "could not be found in the output."
            )
        else:
            warnings.append(
                f"{len(missing_images)} original image payload(s) could not be matched "
                "and may include unsupported package objects."
            )

    if len(output_tables) > len(original_tables):
        warnings.append("The output contains generated or added table content.")

    return IntegrityResult(
        passed=not critical,
        critical_failures=tuple(critical),
        warnings=tuple(warnings),
        original_paragraph_count=len(original_text),
        output_paragraph_count=len(output_text),
        original_table_count=len(original.tables),
        output_table_count=len(formatted.tables),
        original_image_count=len(original_images),
        output_image_count=len(output_images),
        source_sha256=source_hash,
        output_sha256=output_hash,
    )


def release_gate(
    *,
    integrity: IntegrityResult,
    requested_outputs: tuple[str, ...],
    docx_path: Path,
    pdf_path: Path | None,
    mode: str = "integrity",
    pdf_page_count: int | None = None,
    pdf_blank_page_count: int | None = None,
) -> ReleaseGateResult:
    """Block only on integrity loss unless the gate is explicitly disabled."""
    enforce_integrity = mode == "integrity"
    failures = list(integrity.critical_failures) if enforce_integrity else []
    warnings = list(integrity.warnings)

    if not docx_path.is_file():
        message = "DOCX output is missing."
        (failures if enforce_integrity else warnings).append(message)
    if "docx" in requested_outputs:
        try:
            with ZipFile(docx_path) as archive:
                if "word/document.xml" not in archive.namelist():
                    message = "DOCX package has no word/document.xml."
                    (failures if enforce_integrity else warnings).append(message)
        except (BadZipFile, OSError):
            message = "DOCX package could not be opened."
            (failures if enforce_integrity else warnings).append(message)
    if "pdf" in requested_outputs and (pdf_path is None or not pdf_path.is_file()):
        warnings.append("A requested PDF output is unavailable; the Word file is still available.")
    if pdf_blank_page_count is not None and pdf_blank_page_count > 0:
        warnings.append(f"{pdf_blank_page_count} blank pages remain in the rendered PDF.")

    return ReleaseGateResult(
        passed=not failures,
        critical_failures=tuple(failures),
        warnings=tuple(warnings),
        integrity=integrity,
        pdf_page_count=pdf_page_count,
        pdf_blank_page_count=pdf_blank_page_count,
    )
