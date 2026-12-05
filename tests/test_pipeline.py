from __future__ import annotations

from pathlib import Path
import logging

import pytest
from docx import Document

from app.config import settings
from app.formatting.engine import format_document
from app.pipeline import PipelineError, run_job
from app.export.pdf_export import PdfExportDiagnostics, PdfExportResult
from app.layout_quality import LayoutResult


ROOT = Path(__file__).resolve().parents[1]
SAMPLE_B = ROOT / "samples" / "messy" / "sample-b-fake-headings-bold-only.docx"


def test_pipeline_formats_sample_b_to_docx(tmp_path):
    if not SAMPLE_B.is_file():
        pytest.skip("sample B is not present")
    source = tmp_path / "input.docx"
    source.write_bytes(SAMPLE_B.read_bytes())
    result = run_job(source, "general-academic", ["docx"], toc_mode="keep")
    assert result.formatted_docx.is_file()
    assert result.pdf_path is None
    assert "heading_counts" in result.report
    assert "formatting_counts" in result.report


def test_pipeline_reports_pdf_quality_and_original_page_count(tmp_path, monkeypatch):
    monkeypatch.setattr(settings, "quality_compare_original_pdf", True)
    source = tmp_path / "input.docx"
    document = Document()
    document.add_paragraph("CHAPTER 1: INTRODUCTION", style="Heading 1")
    document.add_paragraph("Report body text.")
    document.save(source)
    converted_sources = []

    def fake_export_pdf(docx_path, job_folder):
        converted_sources.append(Path(docx_path).resolve())
        output = Path(job_folder) / f"{Path(docx_path).stem}.pdf"
        output.parent.mkdir(parents=True, exist_ok=True)
        output.write_bytes(b"%PDF")
        page_count = 8 if Path(docx_path).resolve() == source.resolve() else 9
        diagnostics = PdfExportDiagnostics(
            return_code=0, timed_out=False, stdout_tail=[], stderr_tail=[],
            command_line="soffice --headless --convert-to pdf",
            elapsed_seconds=0.1, output_exists=True, output_size_bytes=4,
        )
        return PdfExportResult(output, page_count, diagnostics)

    monkeypatch.setattr("app.pipeline.export_pdf", fake_export_pdf)
    monkeypatch.setattr(
        "app.pipeline.inspect_pdf_quality",
        lambda _path: {"page_count": 9, "blank_page_count": 2},
    )

    result = run_job(source, "general-academic", ["pdf"], toc_mode="keep")

    assert len(converted_sources) == 2
    assert source.resolve() in converted_sources
    assert result.report["original_page_count"] == 8
    assert result.report["formatted_page_count"] == 9
    assert result.report["blank_page_count"] == 2
    assert result.report["conversions"] == 2
    assert "requested_pdf_conversion" in result.report["step_seconds"]
    assert "original_pdf_comparison" in result.report["step_seconds"]
    assert result.report["pdf_quality_status"] == "completed"
    assert result.report["original_pdf_comparison"] == "completed"
    assert any("2 blank pages" in warning for warning in result.report["warnings"])


def test_job_budget_skips_optional_quality_and_toc_work(tmp_path, monkeypatch):
    source = tmp_path / "input.docx"
    document = Document()
    document.add_paragraph("CHAPTER 1: INTRODUCTION", style="Heading 1")
    document.add_paragraph("Report body text.")
    document.save(source)
    converted_sources = []

    def fake_export_pdf(docx_path, job_folder, **_kwargs):
        converted_sources.append(Path(docx_path).resolve())
        output = Path(job_folder) / f"{Path(docx_path).stem}.pdf"
        output.parent.mkdir(parents=True, exist_ok=True)
        output.write_bytes(b"%PDF")
        diagnostics = PdfExportDiagnostics(
            return_code=0, timed_out=False, stdout_tail=[], stderr_tail=[],
            command_line="soffice --headless --convert-to pdf",
            elapsed_seconds=0.1, output_exists=True, output_size_bytes=4,
        )
        return PdfExportResult(output, 1, diagnostics)

    monkeypatch.setattr(settings, "job_time_budget_seconds", 0)
    monkeypatch.setattr(settings, "quality_compare_original_pdf", True)
    monkeypatch.setattr("app.pipeline.export_pdf", fake_export_pdf)
    monkeypatch.setattr(
        "app.pipeline.inspect_pdf_quality",
        lambda _path: pytest.fail("PDF quality check should be skipped after the budget"),
    )

    result = run_job(source, "general-academic", ["both"])

    assert result.formatted_docx.is_file()
    assert result.pdf_path and result.pdf_path.is_file()
    assert converted_sources == [result.formatted_docx.resolve()]
    assert result.report["conversions"] == 1
    assert result.report["formatting_counts"]["toc_page_numbers"] == "pending-in-word"
    assert result.report["pdf_quality_status"] == "skipped_time_budget"
    assert result.report["original_pdf_comparison"] == "skipped_time_budget"
    assert any("job time budget was exceeded" in warning
               for warning in result.report["warnings"])
    formatted = Document(result.formatted_docx)
    update_fields = formatted.settings._element.find(
        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}updateFields"
    )
    assert update_fields is not None
    assert update_fields.get(
        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val"
    ) == "true"


def test_pipeline_reuses_last_toc_pdf_without_final_conversion(tmp_path, monkeypatch):
    source = tmp_path / "input.docx"
    document = Document()
    document.add_paragraph("CHAPTER 1: INTRODUCTION", style="Heading 1")
    document.add_paragraph("Report body text.")
    document.save(source)
    cached_pdf = tmp_path / "last-toc-pass.pdf"
    cached_pdf.write_bytes(b"%PDF cached TOC pass")

    def format_with_cached_toc_pdf(*args, **kwargs):
        result = format_document(*args, **kwargs)
        result.toc_pdf_path = cached_pdf
        result.toc_pdf_page_count = 1
        return result

    monkeypatch.setattr("app.pipeline.format_document", format_with_cached_toc_pdf)
    monkeypatch.setattr(
        "app.pipeline.export_pdf",
        lambda *_args, **_kwargs: pytest.fail("A final PDF conversion is unnecessary"),
    )
    monkeypatch.setattr(
        "app.pipeline.inspect_pdf_quality",
        lambda _path: {"page_count": 1, "blank_page_count": 0},
    )

    result = run_job(source, "general-academic", ["both"], toc_mode="keep")

    assert result.pdf_path and result.pdf_path.read_bytes() == cached_pdf.read_bytes()
    assert result.report["conversions"] == 0
    assert "requested_pdf_conversion" not in result.report["step_seconds"]


def test_pipeline_reports_layout_findings_without_blocking_docx(tmp_path, monkeypatch):
    source = tmp_path / "input.docx"
    document = Document()
    document.add_paragraph("CHAPTER 1: INTRODUCTION", style="Heading 1")
    document.add_paragraph("Report body text.")
    document.save(source)
    monkeypatch.setattr(
        "app.pipeline.verify_layout",
        lambda _path: LayoutResult(
            False, ("A layout check could not be completed.",),
            ("A heading may be stranded.",), 1, 1, 0, 0, 0,
        ),
    )

    result = run_job(source, "general-academic", ["docx"], toc_mode="keep")

    assert result.formatted_docx.is_file()
    assert result.report["release_gate"]["passed"]
    assert not result.report["layout_quality"]["passed"]
    assert not result.report["layout_quality"]["critical_failures"]
    assert any("layout check could not be completed" in warning
               for warning in result.report["warnings"])
    assert any("heading may be stranded" in warning
               for warning in result.report["warnings"])


def test_pipeline_rejects_unknown_template(tmp_path):
    if not SAMPLE_B.is_file():
        pytest.skip("sample B is not present")
    source = tmp_path / "input.docx"
    source.write_bytes(SAMPLE_B.read_bytes())
    with pytest.raises(PipelineError, match="Template"):
        run_job(source, "missing-template", ["docx"])


def test_pipeline_rejects_corrupted_document_and_logs_read_stage(tmp_path, caplog):
    source = tmp_path / "broken.docx"
    source.write_bytes(b"not a word file")
    with caplog.at_level(logging.ERROR, logger="formatly.pipeline"):
        with pytest.raises(PipelineError, match="could not be opened"):
            run_job(source, "general-academic", ["docx"], toc_mode="keep")
    assert "stage=read" in caplog.text
    assert "exception_class=ValueError" in caplog.text
    assert "file_size=15" in caplog.text
    assert "Traceback (most recent call last)" in caplog.text


def test_pipeline_fake_stage_logs_traceback_without_document_text(tmp_path, monkeypatch, caplog):
    source = tmp_path / "private.docx"
    document_text = "StudentPrivateContentXYZ"
    document = Document()
    document.add_paragraph(document_text)
    document.save(source)

    def fail_at_sections(*args, stage_callback=None, **kwargs):
        stage_callback("sections")
        raise RuntimeError(document_text)

    monkeypatch.setattr("app.pipeline.format_document", fail_at_sections)
    with caplog.at_level(logging.ERROR, logger="formatly.pipeline"):
        with pytest.raises(PipelineError) as error:
            run_job(source, "general-academic", ["docx"], toc_mode="keep")
    assert error.value.stage == "sections"
    assert "stage=sections" in caplog.text
    assert "exception_class=RuntimeError" in caplog.text
    assert "job_id=direct-run" in caplog.text
    assert f"file_size={source.stat().st_size}" in caplog.text
    assert "StudentPrivateContentXYZ" not in caplog.text
    assert "[document text]" in caplog.text
