from __future__ import annotations

from io import StringIO
from pathlib import Path

from docx import Document

from app.diagnose import diagnose_document, inspect_unusual_content


ROOT = Path(__file__).resolve().parents[1]
SAMPLE_B = ROOT / "samples" / "messy" / "sample-b-fake-headings-bold-only.docx"


def test_diagnose_normal_sample_reports_each_stage_and_unusual_content(tmp_path, monkeypatch):
    if not SAMPLE_B.is_file():
        import pytest
        pytest.skip("sample B is not present")
    monkeypatch.setattr("app.diagnose.find_soffice", lambda: None)
    monkeypatch.setattr("app.export.pdf_export.find_soffice", lambda: None)
    before = SAMPLE_B.read_bytes()
    output = StringIO()
    result = diagnose_document(SAMPLE_B, output=output)
    assert result["summary"]["read"]["status"] == "OK"
    assert result["summary"]["detect"]["status"] == "OK"
    assert result["summary"]["format"]["status"] == "OK"
    assert result["summary"]["front_matter"]["status"] == "OK"
    assert result["summary"]["sections"]["status"] == "OK"
    assert result["summary"]["pdf"]["status"].startswith("SKIPPED")
    assert "Stage summary:" in output.getvalue()
    assert SAMPLE_B.read_bytes() == before
    assert set(inspect_unusual_content(SAMPLE_B)) == {
        "images", "tables", "text_boxes", "content_controls", "comments",
        "tracked_changes", "fields", "existing_section_breaks", "equations", "footnotes",
    }


def test_diagnose_continues_and_summarizes_injected_stage_failure(tmp_path, monkeypatch):
    source = tmp_path / "simple.docx"
    document = Document()
    document.add_paragraph("A short report")
    document.add_paragraph("CHAPTER ONE: INTRODUCTION", style="Heading 1")
    document.add_paragraph("Some body text.")
    document.save(source)
    monkeypatch.setattr("app.diagnose.find_soffice", lambda: None)
    monkeypatch.setattr("app.export.pdf_export.find_soffice", lambda: None)
    output = StringIO()

    def fail_format():
        raise RuntimeError("diagnostic format fault")

    result = diagnose_document(source, stage_functions={"format": fail_format}, output=output)
    assert "FAILED (RuntimeError)" == result["summary"]["format"]["status"]
    assert result["summary"]["front_matter"]["status"] == "OK"
    assert result["summary"]["sections"]["status"] == "OK"
    assert result["summary"]["pdf"]["status"].startswith("SKIPPED")
    assert "format: FAILED (RuntimeError)" in output.getvalue()
    assert "diagnostic format fault" in output.getvalue()
