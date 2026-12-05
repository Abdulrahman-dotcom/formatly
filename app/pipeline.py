"""Orchestrates detection, formatting, and requested file exports."""
from __future__ import annotations

from dataclasses import asdict, dataclass, field
from pathlib import Path
import logging
import shutil
import tempfile
import time

from pypdf import PdfReader

from app.export.docx_export import export_docx
from app.export.pdf_export import PdfExportError, export_pdf, inspect_pdf_quality
from app.errors import FormatError, safe_stage
from app.formatting.engine import format_document
from app.formatting.front_matter import FrontMatterDetails
from app.template_loader import TemplateLoadError, load_template
from app.formatting.toc import PdfTextProvider
from app.diagnostics import log_job_exception
from app.quality import release_gate, verify_integrity
from app.layout_quality import verify_layout
from app.config import settings


@dataclass
class JobResult:
    formatted_docx: Path
    pdf_path: Path | None
    report: dict
    warnings: list[str] = field(default_factory=list)
    outputs_requested: list[str] = field(default_factory=list)
    pdf_page_count: int | None = None
    timing_seconds: float = 0.0


class PipelineError(FormatError):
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
        "toc_generated": formatted.counts.toc_generated,
        "toc_entries": formatted.counts.toc_entries,
        "lists_generated": list(formatted.counts.lists_generated),
        "replaced_toc_lines": list(formatted.replaced_toc_lines),
        "toc_page_numbers": formatted.counts.toc_page_numbers,
    }


def run_job(input_path: str | Path, template_id: str,
            outputs, *, original_name: str | None = None, cover_mode: str = "keep",
            details: FrontMatterDetails | None = None, toc_mode: str = "generate",
            toc_pdf_text_provider: PdfTextProvider | None = None,
            job_id: str | None = None, file_size: int | None = None) -> JobResult:
    source = Path(input_path)
    started = time.perf_counter()
    current_stage = "format"
    actual_job_id = job_id or "direct-run"
    conversions = 0
    step_seconds: dict[str, float] = {}
    try:
        actual_size = file_size if file_size is not None else source.stat().st_size
    except OSError:
        actual_size = file_size or 0

    def mark_stage(stage: str) -> None:
        nonlocal current_stage
        current_stage = safe_stage(stage)

    def run_stage(stage: str, operation):
        mark_stage(stage)
        try:
            return operation()
        except PdfExportError:
            raise
        except FormatError as exc:
            mark_stage(exc.stage)
            raise
        except Exception as exc:
            raise FormatError(str(exc), stage=current_stage) from exc

    def measured_step(name: str, operation):
        step_started = time.perf_counter()
        try:
            return operation()
        finally:
            step_seconds[name] = step_seconds.get(name, 0.0) + (
                time.perf_counter() - step_started
            )

    def tracked_pdf_export(step: str, docx_path: str | Path, output_dir: str | Path,
                           **kwargs):
        nonlocal conversions
        step_started = time.perf_counter()
        try:
            result = export_pdf(docx_path, output_dir, **kwargs)
            conversions += max(1, result.diagnostics.attempts)
            return result
        except PdfExportError as exc:
            conversions += max(1, exc.diagnostics.attempts)
            raise
        finally:
            step_seconds[step] = step_seconds.get(step, 0.0) + (
                time.perf_counter() - step_started
            )

    def optional_work_available() -> bool:
        return time.perf_counter() - started < settings.job_time_budget_seconds

    try:
        requested = run_stage("format", lambda: normalize_outputs(outputs))
        run_stage("format", lambda: load_template(template_id))
        folder = source.parent
        temporary_output = folder / "formatted-work.docx"
        formatted = measured_step(
            "format",
            lambda: run_stage(
                "format",
                lambda: format_document(
                    source, template_id, temporary_output, cover_mode=cover_mode,
                    details=details, toc_mode=toc_mode,
                    toc_pdf_text_provider=toc_pdf_text_provider,
                    toc_pdf_exporter=lambda path, output_dir, **kwargs: tracked_pdf_export(
                        "toc_pdf_conversion", path, output_dir, **kwargs
                    ),
                    optional_step_allowed=optional_work_available,
                    stage_callback=mark_stage,
                ),
            ),
        )
        output_docx = measured_step(
            "docx_export",
            lambda: run_stage(
                "format",
                lambda: export_docx(formatted.output_path, folder,
                                    original_name or source.name),
            ),
        )
        integrity = measured_step(
            "integrity_verification",
            lambda: verify_integrity(source, output_docx),
        )
        if settings.release_gate == "integrity" and not integrity.passed:
            raise FormatError(
                "Document integrity verification found critical content loss.",
                stage="integrity",
            )
        layout = measured_step(
            "layout_check",
            lambda: verify_layout(output_docx),
        )
        warnings = list(formatted.warnings)
        warnings.extend(layout.warnings)
        warnings.extend(layout.critical_failures)
        layout_report = asdict(layout)
        layout_report["warnings"] = list(layout_report["warnings"]) + list(
            layout_report["critical_failures"]
        )
        layout_report["critical_failures"] = []
        pdf_path = None
        page_count = None
        pdf_status = "not_requested"
        pdf_failure_reason = None
        pdf_quality_status = "not_requested"
        original_pdf_comparison = (
            "not_run" if settings.quality_compare_original_pdf else "disabled"
        )
        if "pdf" in requested:
            pdf_quality_status = "unavailable"
            mark_stage("pdf")
            if formatted.toc_pdf_path is not None and formatted.toc_pdf_path.is_file():
                pdf_path = output_docx.with_suffix(".pdf")
                shutil.copy2(formatted.toc_pdf_path, pdf_path)
                page_count = formatted.toc_pdf_page_count
                pdf_status = "available"
            else:
                try:
                    pdf_path, page_count = run_stage(
                        "pdf",
                        lambda: tracked_pdf_export(
                            "requested_pdf_conversion", output_docx, folder,
                        ),
                    )
                    pdf_status = "available"
                except PdfExportError as exc:
                    log_job_exception(logging.getLogger("formatly.pipeline"), stage="pdf",
                                      job_id=actual_job_id, file_size=actual_size,
                                      path=output_docx, exc=exc,
                                      sensitive_values=([original_name or "",
                                                         Path(original_name).name if original_name else "",
                                                         Path(original_name).stem if original_name else ""]))
                    warnings.append(str(exc))
                    pdf_status = "failed"
                    pdf_failure_reason = str(exc)
        mark_stage("format")
        report = _report(formatted.structure, formatted)
        report["warnings"] = warnings
        report["layout_quality"] = layout_report
        report["pdf_status"] = pdf_status
        report["pdf_quality_status"] = pdf_quality_status
        report["original_pdf_comparison"] = original_pdf_comparison
        if pdf_failure_reason:
            report["pdf_failure_reason"] = pdf_failure_reason
        if page_count is not None:
            report["pdf_page_count"] = page_count
        if pdf_path is not None:
            if not optional_work_available():
                pdf_quality_status = "skipped_time_budget"
                warnings.append(
                    "The job time budget was exceeded; optional PDF quality checks were skipped."
                )
            else:
                try:
                    quality = measured_step(
                        "pdf_quality_check", lambda: inspect_pdf_quality(pdf_path)
                    )
                    pdf_quality_status = "completed"
                    page_count = quality["page_count"]
                    report["pdf_page_count"] = page_count
                    report["formatted_page_count"] = page_count
                    report["blank_page_count"] = quality["blank_page_count"]
                    if quality["blank_page_count"]:
                        warnings.append(
                            f"{quality['blank_page_count']} blank pages in formatted PDF."
                        )
                except Exception as exc:
                    pdf_quality_status = "failed"
                    logger.warning(
                        "PDF quality inspection unavailable for job_id=%s: %s",
                        actual_job_id, type(exc).__name__,
                    )
                    warnings.append("PDF blank-page inspection could not be completed.")
            if settings.quality_compare_original_pdf and optional_work_available():
                with tempfile.TemporaryDirectory(prefix="formatly-original-pdf-") as temporary:
                    try:
                        original_export = tracked_pdf_export(
                            "original_pdf_comparison", source, temporary,
                        )
                        report["original_page_count"] = original_export.page_count
                        original_pdf_comparison = "completed"
                    except PdfExportError as exc:
                        logger.warning(
                            "Original PDF page count unavailable for job_id=%s: %s",
                            actual_job_id, exc,
                        )
                        original_pdf_comparison = "failed"
                        warnings.append("The original PDF page count could not be measured.")
            elif settings.quality_compare_original_pdf:
                original_pdf_comparison = "skipped_time_budget"
                warnings.append(
                    "The job time budget was exceeded; original-PDF comparison was skipped."
                )
        elif settings.quality_compare_original_pdf:
            original_pdf_comparison = "unavailable"
        report["pdf_quality_status"] = pdf_quality_status
        report["original_pdf_comparison"] = original_pdf_comparison
        report["warnings"] = warnings
        blank_count = report.get("blank_page_count")
        gate = release_gate(
            integrity=integrity,
            requested_outputs=tuple(requested),
            docx_path=output_docx,
            pdf_path=pdf_path,
            mode=settings.release_gate,
            pdf_page_count=page_count,
            pdf_blank_page_count=blank_count if isinstance(blank_count, int) else None,
        )
        report["release_gate"] = {
            "passed": gate.passed,
            "critical_failures": list(gate.critical_failures),
            "warnings": list(gate.warnings),
            "integrity": asdict(gate.integrity) if gate.integrity is not None else None,
        }
        if not gate.passed:
            raise FormatError(
                "; ".join(gate.critical_failures),
                stage="integrity" if integrity.critical_failures else "pdf",
            )
        elapsed = round(time.perf_counter() - started, 3)
        report["timing_seconds"] = elapsed
        report["conversions"] = conversions
        report["step_seconds"] = {
            step: round(seconds, 3) for step, seconds in step_seconds.items()
        }
        return JobResult(output_docx, pdf_path, report, warnings, requested, page_count, elapsed)
    except Exception as exc:
        stage = safe_stage(exc.stage) if isinstance(exc, FormatError) else current_stage
        log_job_exception(logging.getLogger("formatly.pipeline"), stage=stage,
                          job_id=actual_job_id, file_size=actual_size,
                          path=source, exc=exc,
                          sensitive_values=([*(details.model_dump().values() if details else ()),
                                             original_name or "",
                                             Path(original_name).name if original_name else "",
                                             Path(original_name).stem if original_name else ""]))
        root_exception = exc
        while isinstance(root_exception, FormatError) and root_exception.__cause__ is not None:
            root_exception = root_exception.__cause__
        if isinstance(root_exception, (ValueError, OSError, TemplateLoadError)):
            raise PipelineError(str(exc), stage=stage) from exc
        raise PipelineError("The document could not be formatted. Please check the file and try again.",
                            stage=stage) from exc
    finally:
        if "temporary_output" in locals():
            temporary_output.unlink(missing_ok=True)
            temporary_output.with_name(f"{temporary_output.stem}-toc-preview.pdf").unlink(missing_ok=True)
