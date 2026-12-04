from pathlib import Path

from docx import Document
from docx.shared import Inches

from app.quality import release_gate, verify_integrity


def _make_doc(path: Path, text: str, *, table: bool = False, image: bytes | None = None) -> None:
    document = Document()
    document.add_paragraph(text)
    if table:
        document.add_table(rows=1, cols=1).cell(0, 0).text = "Table cell"
    if image:
        import io
        document.add_picture(io.BytesIO(image), width=Inches(0.5))
    document.save(path)


def test_integrity_passes_when_original_text_tables_and_images_are_preserved(tmp_path):
    source = tmp_path / "source.docx"
    output = tmp_path / "output.docx"
    _make_doc(source, "Original text", table=True)
    _make_doc(output, "Generated cover", table=True)

    document = Document(output)
    document.add_paragraph("Original text")
    document.save(output)

    result = verify_integrity(source, output)

    assert result.passed
    assert not result.critical_failures
    assert result.original_table_count == 1
    assert result.output_table_count == 1


def test_integrity_detects_missing_paragraph_content(tmp_path):
    source = tmp_path / "source.docx"
    output = tmp_path / "output.docx"
    _make_doc(source, "Content that must survive")
    _make_doc(output, "Different content")

    result = verify_integrity(source, output)

    assert not result.passed
    assert result.critical_failures


def test_integrity_detects_missing_table_or_image(tmp_path):
    source = tmp_path / "source.docx"
    output = tmp_path / "output.docx"
    _make_doc(source, "Original", table=True)
    _make_doc(output, "Original")

    result = verify_integrity(source, output)

    assert not result.passed
    assert any("table loss" in failure for failure in result.critical_failures)


def test_release_gate_warns_but_does_not_block_missing_requested_pdf(tmp_path):
    source = tmp_path / "source.docx"
    output = tmp_path / "output.docx"
    _make_doc(source, "Original")
    _make_doc(output, "Original")
    integrity = verify_integrity(source, output)

    gate = release_gate(
        integrity=integrity,
        requested_outputs=("docx", "pdf"),
        docx_path=output,
        pdf_path=None,
    )

    assert gate.passed
    assert not gate.critical_failures
    assert any("PDF output is unavailable" in warning for warning in gate.warnings)
