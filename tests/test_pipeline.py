from __future__ import annotations

from pathlib import Path
import logging

import pytest
from docx import Document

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
    assert any("2 blank pages" in warning for warning in result.report["warnings"])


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
