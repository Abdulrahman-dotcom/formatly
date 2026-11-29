from pathlib import Path

import pytest
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

from app.analysis.heading_detector import detect_structure, heading_level
from app.analysis.reader import read_document


def test_numbered_heading_levels():
    assert heading_level("CHAPTER ONE") == 1
    assert heading_level("CHAPTER 1: Introduction") == 1
    assert heading_level("Chapter Two: Literature Review") == 1
    assert heading_level("1.0 INTRODUCTION") == 1
    assert heading_level("1.2.3 Title") == 3
    assert heading_level("1.2 Background of the Study") == 2
    assert heading_level("A normal sentence.") is None


@pytest.mark.parametrize("phrase", ["Abstract", "Acknowledgements", "List of Figures", "Appendices", "References"])
def test_section_keywords(tmp_path, phrase):
    path = tmp_path / "section.docx"
    doc = Document(); doc.add_paragraph(phrase); doc.save(path)
    structure = detect_structure(path)
    found = [s.title for s in structure.front_matter + structure.back_matter]
    assert found == [phrase]


def test_detects_real_fake_caps_and_captions(tmp_path):
    path = tmp_path / "mixed.docx"
    doc = Document()
    p = doc.add_paragraph("A Carefully Centred Project Title")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.runs[0].font.size = Pt(20)
    doc.add_paragraph("CHAPTER ONE", style="Heading 1")
    p = doc.add_paragraph("Bold-only heading"); p.runs[0].bold = True
    doc.add_paragraph("This is a longer body paragraph that follows the heading and explains the topic in more detail.")
    doc.add_paragraph("METHODOLOGY")
    doc.add_paragraph("Figure 2.1: Study location")
    table = doc.add_table(rows=1, cols=1); table.cell(0, 0).text = "1.2 A heading hidden in a table"
    doc.add_paragraph("1.2.3 A numbered subsection")
    doc.save(path)
    structure = detect_structure(path)
    texts = [h.text for h in structure.headings]
    assert structure.title == "A Carefully Centred Project Title"
    assert "CHAPTER ONE" in texts
    assert "Bold-only heading" in texts
    assert "METHODOLOGY" in texts
    assert "1.2.3 A numbered subsection" in texts
    assert all("table" not in h.text.lower() for h in structure.headings)
    assert len(structure.captions) == 1
    assert any(b["kind"] == "table" for b in read_document(path))


def test_empty_document_is_valid(tmp_path):
    path = tmp_path / "empty.docx"
    Document().save(path)
    structure = detect_structure(path)
    assert structure.title is None
    assert structure.headings == []


def test_bad_input_has_friendly_error(tmp_path):
    path = tmp_path / "not.docx"
    path.write_text("not a docx", encoding="utf-8")
    with pytest.raises(ValueError, match="could not be opened"):
        detect_structure(path)
    with pytest.raises(ValueError, match=".docx"):
        read_document(tmp_path / "file.txt")


def test_messy_samples_if_present():
    folder = Path(__file__).parents[1] / "samples" / "messy"
    files = list(folder.glob("*.docx"))
    if not files:
        pytest.skip("samples/messy has no .docx files")
    detected = False
    for path in files:
        structure = detect_structure(path)
        detected = detected or bool(structure.headings)
    assert detected
