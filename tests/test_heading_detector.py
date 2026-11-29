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
    assert heading_level("2.0 Literature Review") == 1
    assert heading_level("1.10 Results") == 2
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


@pytest.mark.parametrize(("phrase", "expected_group"), [
    ("Acknowledgement", "front"), ("Acknowledgements", "front"),
    ("Acknowledgment", "front"), ("Acknowledgments", "front"),
    ("Cover Page", "front"), ("Title Page", "front"),
    ("Certification", "front"), ("Approval", "front"),
    ("Declaration", "front"), ("Dedication", "front"), ("Abstract", "front"),
    ("Table of Contents", "front"), ("List of Figures", "front"),
    ("List of Tables", "front"), ("List of Abbreviation", "front"),
    ("List of Abbreviations", "front"), ("References", "back"),
    ("Bibliography", "back"), ("Appendix", "back"), ("Appendices", "back"),
])
@pytest.mark.parametrize("case_variant", [lambda value: value, lambda value: value.swapcase()])
def test_all_section_keyword_variants_are_case_insensitive(tmp_path, phrase, expected_group, case_variant):
    path = tmp_path / "keyword.docx"
    doc = Document()
    doc.add_paragraph(case_variant(phrase) + ":")
    doc.save(path)
    structure = detect_structure(path)
    selected = structure.front_matter if expected_group == "front" else structure.back_matter
    other = structure.back_matter if expected_group == "front" else structure.front_matter
    assert len(selected) == 1
    assert not other


def test_long_sentence_containing_references_is_not_back_matter(tmp_path):
    path = tmp_path / "sentence.docx"
    doc = Document()
    doc.add_paragraph("This paragraph discusses references to the earlier findings and explains the results in detail.")
    doc.save(path)
    structure = detect_structure(path)
    assert structure.back_matter == []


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


def test_bold_large_noncentered_first_line_is_title_not_heading(tmp_path):
    path = tmp_path / "bold-title.docx"
    doc = Document()
    title = doc.add_paragraph("A Bold Project Title")
    title.runs[0].bold = True
    title.runs[0].font.size = Pt(16)
    doc.add_paragraph("This ordinary body paragraph uses the normal document font size.")
    doc.add_paragraph("CHAPTER ONE", style="Heading 1")
    doc.add_paragraph("Chapter content continues here with more than enough text to be body prose.")
    doc.save(path)
    structure = detect_structure(path)
    assert structure.title == "A Bold Project Title"
    assert "A Bold Project Title" not in [heading.text for heading in structure.headings]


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
