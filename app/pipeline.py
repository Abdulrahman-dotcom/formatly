"""Orchestrates detection, formatting, and requested file exports."""
from __future__ import annotations

from dataclasses import asdict, dataclass, field
from pathlib import Path
import time

from app.analysis.heading_detector import detect_structure
from app.export.docx_export import export_docx
from app.export.pdf_export import PdfExportError, export_pdf
from app.formatting.engine import format_document
from app.formatting.front_matter import FrontMatterDetails
from app.template_loader import TemplateLoadError, load_template


@dataclass
class JobResult:
    formatted_docx: Path
    pdf_path: Path | None
    report: dict
    warnings: list[str] = field(default_factory=list)
    outputs_requested: list[str] = field(default_factory=list)
    pdf_page_count: int | None = None
    timing_seconds: float = 0.0


class PipelineError(ValueError):
    """A friendly pipeline input or formatting error."""


def normalize_outputs(outputs) -> list[str]:
    if isinstance(outputs, str):
        values = outputs.split(",")
    else:
        values = []
        for value in outputs or []:
            values.extend(str(value).split(","))
    values = [value.strip().casefold() for value in values if value and value.strip()]
    if not values:
        values = ["both"]
    if "both" in values:
        return ["docx", "pdf"]
    if any(value not in {"docx", "pdf"} for value in values):
        raise PipelineError("Choose docx, pdf, or both for the output format.")
    return list(dict.fromkeys(values))


def _report(structure, formatted) -> dict:
    return {
        "title": structure.title,
        "chapters": [item.text for item in structure.chapters],
        "chapter_count": len(structure.chapters),
        "heading_counts": {f"level_{level}": sum(item.level == level for item in structure.headings)
                           for level in (1, 2, 3)},
        "front_matter": [item.title for item in structure.front_matter],
        "back_matter": [item.title for item in structure.back_matter],
        "cover_page_lines": structure.cover_page_lines,
        "captions": [item.text for item in structure.captions],
        "needs_review": [{"text": item.text, "confidence": item.confidence,
                          "reasons": list(item.reasons)} for item in structure.needs_review],
        "formatting_counts": asdict(formatted.counts),
        "warnings": list(formatted.warnings),
        "sections_created": formatted.counts.sections_created,
        "cover_generated": formatted.counts.cover_generated,
        "replaced_cover_lines": list(formatted.replaced_cover_lines),
        "front_matter_omitted_lines": list(formatted.front_matter_omitted_lines),
    }


def run_job(input_path: str | Path, template_id: str,
            outputs, *, original_name: str | None = None, cover_mode: str = "keep",
            details: FrontMatterDetails | None = None) -> JobResult:
    source = Path(input_path)
    started = time.perf_counter()
    requested = normalize_outputs(outputs)
    try:
        load_template(template_id)
        structure = detect_structure(source)
    except (TemplateLoadError, ValueError, OSError) as exc:
        raise PipelineError(str(exc)) from exc
    folder = source.parent
    temporary_output = folder / "formatted-work.docx"
    try:
        formatted = format_document(source, template_id, temporary_output,
                                   cover_mode=cover_mode, details=details)
        output_docx = export_docx(formatted.output_path, folder, original_name or source.name)
        warnings = list(formatted.warnings)
        pdf_path = None
        page_count = None
        if "pdf" in requested:
            try:
                pdf_path, page_count = export_pdf(output_docx, folder)
            except PdfExportError as exc:
                import logging
                logging.getLogger("formatly.pipeline").error(
                    "PDF export failed; diagnostic details: %r", exc.diagnostic_dict())
                warnings.append(str(exc))
        report = _report(structure, formatted)
        report["warnings"] = warnings
        if page_count is not None:
            report["pdf_page_count"] = page_count
        elapsed = round(time.perf_counter() - started, 3)
        report["timing_seconds"] = elapsed
        return JobResult(output_docx, pdf_path, report, warnings, requested, page_count, elapsed)
    except (ValueError, OSError, TemplateLoadError) as exc:
        if isinstance(exc, PipelineError):
            raise
        raise PipelineError(str(exc)) from exc
    except Exception as exc:
        import logging
        logging.getLogger("formatly.pipeline").exception("Formatting pipeline failed")
        raise PipelineError("The document could not be formatted. Please check the file and try again.") from exc
    finally:
        temporary_output.unlink(missing_ok=True)
