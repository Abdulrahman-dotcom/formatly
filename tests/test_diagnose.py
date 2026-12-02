from __future__ import annotations

from io import StringIO
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree
from docx import Document
from docx.oxml.ns import qn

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
    assert "Quality:" in output.getvalue()
    assert "pages before: Unavailable" in output.getvalue()
    assert "Detected structure:" in output.getvalue()
    assert "title:" in output.getvalue()
    assert "cover lines:" in output.getvalue()
    assert "first front matter heading:" in output.getvalue()
    assert "first chapter heading:" in output.getvalue()
    assert "headings by level:" in output.getvalue()
    assert result["quality"]["empty_headings"] == 0
    assert result["quality"]["headings_ending_in_page_number"] == 0
    assert result["quality"]["sections"]
    assert SAMPLE_B.read_bytes() == before
    assert set(inspect_unusual_content(SAMPLE_B)) == {
        "images", "tables", "text_boxes", "content_controls", "comments",
        "tracked_changes", "fields", "existing_section_breaks", "equations", "footnotes",
        "missing_builtin_styles",
    }
    assert isinstance(result["unusual_content"]["missing_builtin_styles"], int)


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


def test_diagnose_corrupt_document_reports_failures_and_continues(tmp_path, monkeypatch):
    source = tmp_path / "corrupt.docx"
    source.write_bytes(b"not a Word document")
    monkeypatch.setattr("app.diagnose.find_soffice", lambda: None)
    monkeypatch.setattr("app.export.pdf_export.find_soffice", lambda: None)
    output = StringIO()

    result = diagnose_document(source, output=output)

    assert result["summary"]["read"]["status"].startswith("FAILED")
    assert result["summary"]["detect"]["status"].startswith("FAILED")
    assert result["summary"]["format"]["status"] == "FAILED (ValueError at read)"
    assert result["summary"]["front_matter"]["status"] == "SKIPPED (structure unavailable)"
    assert result["summary"]["sections"]["status"] == "SKIPPED (structure unavailable)"
    assert result["summary"]["pdf"]["status"] == "SKIPPED (formatted output unavailable)"
    assert "read failed" in output.getvalue()
    assert "missing_builtin_styles:" in output.getvalue()


def test_unusual_content_counts_only_missing_style_definitions(tmp_path):
    complete = tmp_path / "complete.docx"
    sparse = tmp_path / "one-missing-style.docx"
    document = Document()
    document.add_paragraph("A short report")
    document.save(complete)

    with ZipFile(complete) as source, ZipFile(sparse, "w", ZIP_DEFLATED) as output:
        for item in source.infolist():
            contents = source.read(item.filename)
            if item.filename == "word/styles.xml":
                root = etree.fromstring(contents)
                style = next(style for style in root.findall(qn("w:style"))
                             if style.get(qn("w:styleId")) == "Heading2")
                root.remove(style)
                contents = etree.tostring(
                    root, xml_declaration=True, encoding="UTF-8", standalone=True
                )
            output.writestr(item, contents)

    assert inspect_unusual_content(sparse)["missing_builtin_styles"] == 1
