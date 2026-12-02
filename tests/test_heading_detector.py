from pathlib import Path
from io import BytesIO
import struct
import zlib

import pytest
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

from app.analysis.heading_detector import build_debug_listing, build_report, detect_structure, heading_level
from app.analysis.reader import read_document
from app.analysis.structure import DocumentStructure, Heading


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
    assert heading_level("1. The system shall allow lecturers to upload results.") is None


def test_bare_number_list_is_not_a_chapter_but_heading_style_is(tmp_path):
    path = tmp_path / "numbered-list.docx"
    doc = Document()
    doc.add_paragraph("1. The system shall allow lecturers to upload results.")
    doc.add_paragraph("2. Students can view their results online.")
    doc.add_paragraph("3. Administrators may update records.")
    doc.add_paragraph("1. Introduction", style="Heading 1")
    doc.save(path)
    structure = detect_structure(path)
    assert [h.text for h in structure.headings] == ["1. Introduction"]
    assert [h.text for h in structure.chapters] == ["1. Introduction"]


def test_consecutive_bold_bare_number_paragraphs_are_a_list(tmp_path):
    path = tmp_path / "bold-numbered-list.docx"
    doc = Document()
    for text in ("1. Overview", "2. Scope", "3. Goals"):
        paragraph = doc.add_paragraph(text)
        paragraph.runs[0].bold = True
    doc.save(path)
    structure = detect_structure(path)
    assert structure.headings == []
    assert structure.chapters == []


def test_bold_numbered_decimal_remains_level_two(tmp_path):
    path = tmp_path / "bold-numbered.docx"
    doc = Document()
    paragraph = doc.add_paragraph("1.1 Background")
    paragraph.runs[0].bold = True
    doc.save(path)
    structure = detect_structure(path)
    assert [(h.text, h.level) for h in structure.headings] == [("1.1 Background", 2)]


def test_short_bold_heading_with_long_body_has_point65_confidence(tmp_path):
    path = tmp_path / "bold-confidence.docx"
    doc = Document()
    title = doc.add_paragraph("Project Title")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.runs[0].font.size = Pt(20)
    heading = doc.add_paragraph("Bold-only heading")
    heading.runs[0].bold = True
    doc.add_paragraph(
        "This paragraph contains enough ordinary prose words to confirm the following line is a heading here.")
    doc.save(path)
    structure = detect_structure(path)
    detected = next(h for h in structure.headings if h.text == "Bold-only heading")
    assert detected.confidence == .65


def test_short_all_caps_heading_before_caption_has_point60_confidence(tmp_path):
    path = tmp_path / "caps-confidence.docx"
    doc = Document()
    doc.add_paragraph("METHODOLOGY")
    doc.add_paragraph("Figure 1: Study location")
    doc.save(path)
    structure = detect_structure(path)
    detected = next(h for h in structure.headings if h.text == "METHODOLOGY")
    assert detected.confidence == .60


def test_section_numbered_heading_is_not_cover_content(tmp_path):
    path = tmp_path / "number-before-abstract.docx"
    doc = Document()
    title = doc.add_paragraph("Project Title")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.runs[0].font.size = Pt(20)
    heading = doc.add_paragraph("1.1 Background")
    heading.runs[0].bold = True
    doc.add_paragraph("Abstract")
    doc.save(path)
    structure = detect_structure(path)
    assert [(h.text, h.level) for h in structure.headings] == [("1.1 Background", 2)]
    assert "1.1 Background" not in structure.cover_page_lines


def test_low_confidence_is_only_needs_review_and_serialized(tmp_path):
    path = tmp_path / "review.docx"
    doc = Document()
    title = doc.add_paragraph("Project Title")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.runs[0].font.size = Pt(20)
    doc.add_paragraph("This normal paragraph gives some context before the possible heading.")
    possible_heading = doc.add_paragraph("Maybe a heading")
    possible_heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph(
        "This normal body paragraph contains more than sixteen words so the candidate receives the following-body signal.")
    doc.save(path)
    structure = detect_structure(path)
    assert structure.headings == []
    assert len(structure.needs_review) == 1
    uncertain = structure.needs_review[0]
    assert uncertain.text == "Maybe a heading"
    assert .4 <= uncertain.confidence < .6
    assert uncertain.confidence == .46
    assert uncertain.reasons
    needs_review_json = structure.to_dict()["needs_review"]
    assert len(needs_review_json) == 1
    assert needs_review_json[0]["text"] == "Maybe a heading"
    assert needs_review_json[0]["confidence"] == .46
    assert needs_review_json[0]["reasons"]
    assert "Needs review:" in build_report(structure)
    assert "Maybe a heading" in build_report(structure)


def test_lone_all_caps_line_scores_point60_and_counts_as_heading(tmp_path):
    path = tmp_path / "lone-caps-heading.docx"
    doc = Document()
    doc.add_paragraph("MAYBE A HEADING")
    doc.save(path)
    structure = detect_structure(path)
    assert [(heading.text, heading.confidence) for heading in structure.headings] == [
        ("MAYBE A HEADING", .60)]
    assert structure.needs_review == []


def test_bold_short_sentence_can_remain_a_candidate_but_long_emphasis_is_not(tmp_path):
    path = tmp_path / "bold-sentences.docx"
    doc = Document()
    title = doc.add_paragraph("Project Title")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.runs[0].font.size = Pt(20)
    short = doc.add_paragraph("The system shall work for students.")
    short.runs[0].bold = True
    long = doc.add_paragraph(
        "It is very important to note that every student record must be backed up regularly, and this applies to all departments.")
    long.runs[0].bold = True
    doc.save(path)
    structure = detect_structure(path)
    assert any(h.text == "The system shall work for students." for h in structure.headings + structure.needs_review)
    assert not any(h.text == long.text for h in structure.headings + structure.needs_review)


def test_cover_lines_are_not_headings(tmp_path):
    path = tmp_path / "cover.docx"
    doc = Document()
    title = doc.add_paragraph("A Project Title")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.runs[0].bold = True
    title.runs[0].font.size = Pt(22)
    for line in ("A PROJECT SUBMITTED TO THE DEPARTMENT OF COMPUTER SCIENCE", "BY", "SAMPLE STUDENT", "JUNE 2026"):
        p = doc.add_paragraph(line)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.runs[0].bold = True
    doc.add_paragraph("Certification")
    doc.add_paragraph("CHAPTER ONE: INTRODUCTION", style="Heading 1")
    doc.save(path)
    structure = detect_structure(path)
    assert structure.cover_lines == 4
    assert all(line not in [h.text for h in structure.headings] for line in (
        "A PROJECT SUBMITTED TO THE DEPARTMENT OF COMPUTER SCIENCE", "BY", "SAMPLE STUDENT", "JUNE 2026"))


def test_image_first_paragraph_keeps_all_short_cover_lines_out_of_headings(tmp_path):
    def png_chunk(kind, data):
        return (struct.pack(">I", len(data)) + kind + data
                + struct.pack(">I", zlib.crc32(kind + data) & 0xFFFFFFFF))

    image = (
        b"\x89PNG\r\n\x1a\n"
        + png_chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0))
        + png_chunk(b"IDAT", zlib.compress(b"\x00\xff\xff\xff"))
        + png_chunk(b"IEND", b"")
    )
    path = tmp_path / "image-first-cover.docx"
    doc = Document()
    logo = doc.add_paragraph(style="Heading 1")
    logo.add_run().add_picture(BytesIO(image))
    cover = (
        "A REPORT ON INDUSTRIAL TRAINING",
        "UNDERTAKEN AT",
        "NEUROAIDS LABORATORY",
        "COLLEGE OF MEDICINE",
        "UNIVERSITY COLLEGE",
        "BY",
        "SAMPLE STUDENT",
        "JUNE 2026",
    )
    for line in cover:
        paragraph = doc.add_paragraph(line, style="Heading 1")
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.runs[0].bold = True
    doc.add_paragraph("CERTIFICATION", style="Heading 1")
    doc.add_paragraph("This report was reviewed and certified by the supervisor.")
    doc.add_paragraph("CHAPTER ONE: INTRODUCTION", style="Heading 1")
    doc.add_paragraph("The report introduces the industrial training experience.")
    doc.save(path)

    structure = detect_structure(path)

    assert structure.title == cover[0]
    assert structure.cover_page_lines == list(cover[1:])
    assert structure.front_matter[0].title == "CERTIFICATION"
    assert structure.chapters[0].text == "CHAPTER ONE: INTRODUCTION"
    assert not any(heading.text in cover for heading in structure.headings)


def test_typed_contents_and_figure_table_plate_entries_are_not_detected(tmp_path):
    path = tmp_path / "typed-contents.docx"
    doc = Document()
    doc.add_paragraph("TABLE OF CONTENTS", style="Heading 1")
    doc.add_paragraph("Chapter 1:-Introduction5", style="Heading 1")
    doc.add_paragraph("Chapter 2;-Description of establishment\t7", style="Heading 1")
    doc.add_paragraph("CHAPTER 3: Summary and recommendations")
    doc.add_paragraph("1.1:-Background")

    overview = doc.add_paragraph("Report overview")
    overview.runs[0].bold = True
    doc.add_paragraph(
        "This overview paragraph contains ordinary body text and supports the heading candidate.")

    doc.add_paragraph("LIST OF FIGURES", style="Heading 1")
    doc.add_paragraph("Figure 1: Equipment layout\t9", style="Caption")
    doc.add_paragraph("LIST OF TABLES", style="Heading 1")
    doc.add_paragraph("Table 1: Weekly activities.....10", style="Heading 2")
    doc.add_paragraph("LIST OF PLATES", style="Heading 1")
    doc.add_paragraph("Plate 1: Laboratory view11", style="Heading 2")

    doc.add_paragraph("CHAPTER ONE: INTRODUCTION", style="Heading 1")
    doc.add_paragraph("1.1 Background")
    doc.add_paragraph("3.4.1 Laboratory procedure")
    doc.save(path)

    structure = detect_structure(path)

    typed_entries = {
        "Chapter 1:-Introduction5",
        "Chapter 2;-Description of establishment\t7",
        "CHAPTER 3: Summary and recommendations",
        "1.1:-Background",
        "Figure 1: Equipment layout\t9",
        "Table 1: Weekly activities.....10",
        "Plate 1: Laboratory view11",
    }
    assert [chapter.text for chapter in structure.chapters] == ["CHAPTER ONE: INTRODUCTION"]
    assert "Report overview" in [heading.text for heading in structure.headings]
    assert not typed_entries.intersection(heading.text for heading in structure.headings)
    assert not typed_entries.intersection(caption.text for caption in structure.captions)
    assert "list of plates" in [section.kind for section in structure.front_matter]
    assert [heading.level for heading in structure.headings if heading.text == "1.1 Background"] == [2]
    assert [heading.level for heading in structure.headings
            if heading.text == "3.4.1 Laboratory procedure"] == [3]


def test_field_labels_and_certification_signature_lines_are_not_headings(tmp_path):
    path = tmp_path / "field-labels.docx"
    doc = Document()
    doc.add_paragraph("Project title")
    doc.add_paragraph("MATERIALS:")
    doc.add_paragraph("1. Ethanol")
    doc.add_paragraph("2. Specimen tubes")
    doc.add_paragraph("PROCEDURE;")
    doc.add_paragraph("The specimen was prepared.")
    doc.add_paragraph("SPECIMEN:")
    doc.add_paragraph("Blood sample")
    doc.add_paragraph("CERTIFICATION")
    for text in (
        "OLANREWAJU FATHIA OPEYEMI ____",
        "SIWES SUPERVISOR SIGNATURE AND DATE",
        "DATE: ______",
    ):
        paragraph = doc.add_paragraph(text)
        paragraph.runs[0].bold = True
    doc.add_paragraph("CHAPTER 1: INTRODUCTION", style="Heading 1")
    doc.add_paragraph("CHAPTER 2: LITERATURE REVIEW", style="Heading 1")
    doc.add_paragraph("MATERIALS:", style="Heading 2")
    doc.save(path)

    structure = detect_structure(path)

    detected = {heading.text for heading in structure.headings}
    assert detected == {
        "CHAPTER 1: INTRODUCTION",
        "CHAPTER 2: LITERATURE REVIEW",
        "MATERIALS:",
    }
    assert not detected.intersection({
        "PROCEDURE;", "SPECIMEN:", "OLANREWAJU FATHIA OPEYEMI ____",
        "SIWES SUPERVISOR SIGNATURE AND DATE", "DATE: ______",
    })


@pytest.mark.parametrize("label", ["APPENDIX A", "Appendix B: Questionnaire", "APPENDIX 1",
                                    "Appendices", "APPENDIX A: Sample Source Code"])
def test_appendix_variants_are_back_matter_even_with_heading_style(tmp_path, label):
    path = tmp_path / "appendix.docx"
    doc = Document()
    doc.add_paragraph(label, style="Heading 1")
    doc.save(path)
    structure = detect_structure(path)
    assert len(structure.back_matter) == 1
    assert structure.back_matter[0].title == label
    assert structure.headings == []


def test_separate_chapter_marker_and_title_merge_but_keep_positions(tmp_path):
    path = tmp_path / "split-chapter.docx"
    doc = Document()
    doc.add_paragraph("CHAPTER ONE")
    title = doc.add_paragraph("INTRODUCTION")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.save(path)
    structure = detect_structure(path)
    assert [(h.text, h.level) for h in structure.headings] == [("CHAPTER ONE: INTRODUCTION", 1)]
    assert structure.headings[0].positions == [0, 1]
    assert len(structure.chapters) == 1


def test_chapter_marker_does_not_merge_with_mixed_case_left_bold_line(tmp_path):
    path = tmp_path / "chapter-followed-by-heading.docx"
    doc = Document()
    doc.add_paragraph("CHAPTER ONE")
    following = doc.add_paragraph("Bold-only heading")
    following.runs[0].bold = True
    doc.add_paragraph("This longer paragraph provides body text after the independent heading.")
    doc.save(path)
    structure = detect_structure(path)
    assert [h.text for h in structure.headings] == ["CHAPTER ONE", "Bold-only heading"]
    assert [h.positions for h in structure.headings] == [[0], [1]]


def test_unnumbered_bold_caps_inside_chapters_is_level_two(tmp_path):
    path = tmp_path / "caps-heading-in-chapter.docx"
    doc = Document()
    doc.add_paragraph("CHAPTER ONE", style="Heading 1")
    doc.add_paragraph("1.1 Background")
    scope = doc.add_paragraph("SCOPE OF THE STUDY")
    scope.runs[0].bold = True
    doc.add_paragraph("CHAPTER TWO", style="Heading 1")
    doc.save(path)
    structure = detect_structure(path)
    scope_heading = next(h for h in structure.headings if h.text == "SCOPE OF THE STUDY")
    assert scope_heading.level == 2


def test_unnumbered_prominence_ranks_levels(tmp_path):
    path = tmp_path / "prominence.docx"
    doc = Document()
    title = doc.add_paragraph("Prominence Test Document")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.runs[0].bold = True
    title.runs[0].font.size = Pt(22)
    for _ in range(4):
        body = doc.add_paragraph("This paragraph contains ordinary content and establishes the regular body font size.")
        body.runs[0].font.size = Pt(10)
    for label, size in (("Introduction", 16), ("Background", 14), ("Details", 12)):
        p = doc.add_paragraph(label)
        p.runs[0].bold = True
        p.runs[0].font.size = Pt(size)
    doc.save(path)
    structure = detect_structure(path)
    assert [(h.text, h.level) for h in structure.headings] == [
        ("Introduction", 1), ("Background", 2), ("Details", 3)]


def test_heading_one_style_counts_as_chapter_without_chapter_word(tmp_path):
    path = tmp_path / "styled-chapter.docx"
    doc = Document()
    doc.add_paragraph("Introduction", style="Heading 1")
    doc.save(path)
    structure = detect_structure(path)
    assert len(structure.chapters) == 1
    assert structure.chapters[0].text == "Introduction"


def test_debug_listing_includes_headings_cover_and_needs_review():
    structure = DocumentStructure(
        headings=[Heading("Introduction", 1, 3, .84, ["bold text", "all caps"])],
        needs_review=[Heading("Possible heading", 2, 7, .52, ["short line"], True)],
        cover_lines=2,
        cover_page_lines=["Submitted to the Department", "BY"],
    )
    output = build_debug_listing(structure)
    assert "L1 | 0.84 | Introduction | bold text, all caps" in output
    assert "- Submitted to the Department" in output
    assert "- BY" in output
    assert "- Possible heading | 0.52 | short line" in output


@pytest.mark.parametrize("phrase", ["Abstract", "Acknowledgements", "List of Figures",
                                    "List of Tables", "List of Plates", "Appendices", "References"])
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
    ("List of Tables", "front"), ("List of Plates", "front"),
    ("List of Abbreviation", "front"),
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


@pytest.mark.parametrize(("filename", "expected"), [
    ("sample-a-clean-heading-styles.docx", (5, (5, 17, 4), 7, 2,
        ["REFERENCES", "APPENDIX A: Sample Source Code"], None,
        "Design and Implementation of an Online Student Result Management System")),
    ("sample-b-fake-headings-bold-only.docx", (5, (5, 17, 4), 7, 2,
        ["REFERENCES", "APPENDIX A"], 4,
        "Design and Implementation of an Online Student Result Management System")),
    ("sample-c-very-messy.docx", (5, (5, 15, 2), 6, 2, ["References:"], None,
        "Design and Implementation of an Online Student Result Management System")),
    ("sample-d-short-seminar-report.docx", (0, (4, 0, 0), 1, 0, ["References"], None,
        "Effects of Social Media on Student Study Habits")),
])
def test_answer_key_counts_for_each_available_sample(filename, expected):
    folder = Path(__file__).parents[1] / "samples" / "messy"
    path = folder / filename
    if not path.exists():
        pytest.skip(f"{path.name} is not available")
    structure = detect_structure(path)
    wanted_chapters, wanted_levels, wanted_front, wanted_captions, wanted_back, wanted_cover, wanted_title = expected
    actual = (len(structure.chapters),
              tuple(sum(h.level == level for h in structure.headings) for level in (1, 2, 3)),
              len(structure.front_matter), len(structure.captions),
              [section.title for section in structure.back_matter])
    assert actual == (wanted_chapters, wanted_levels, wanted_front, wanted_captions, wanted_back)
    assert structure.title is not None and structure.title.casefold() == wanted_title.casefold()
    assert all(h.confidence >= .6 for h in structure.headings)
    assert all(h.confidence < .6 for h in structure.needs_review)
    assert len(structure.to_dict()["needs_review"]) == len(structure.needs_review)
    cover_unit = "line" if structure.cover_lines == 1 else "lines"
    assert f"Cover page: {structure.cover_lines} {cover_unit}" in build_report(structure)
    if wanted_cover is not None:
        assert structure.cover_lines == wanted_cover
    if filename.startswith("sample-b"):
        lines = ("A PROJECT SUBMITTED TO THE DEPARTMENT OF COMPUTER SCIENCE", "BY", "SAMPLE STUDENT", "JUNE 2026")
        headings = [h.text.casefold() for h in structure.headings + structure.needs_review]
        assert not any(line.casefold() in text for line in lines for text in headings)
        assert "CHAPTER ONE: INTRODUCTION" in [h.text for h in structure.headings]
    if filename.startswith("sample-c"):
        trap_lines = (
            "1. The system shall allow lecturers to upload results.",
            "2. The system shall allow students to view their results.",
            "3. The system shall keep a log of every change.",
            "It is very important to note that every student record must be backed up regularly, and this applies to all departments.",
            "The list of references used in this chapter appears at the end of the report, and the abstract summarises the key points.",
            "2.2.1 Technology Acceptance Model", "CHAPTER SIX",
        )
        detected = [h.text for h in structure.headings + structure.needs_review]
        assert not any(trap in text for trap in trap_lines for text in detected)
        assert "CHAPTER ONE: INTRODUCTION" in [h.text for h in structure.headings]
        assert "CHAPTER FIVE: SUMMARY, CONCLUSION AND RECOMMENDATIONS" in [
            h.text for h in structure.headings]
