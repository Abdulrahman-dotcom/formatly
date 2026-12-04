from __future__ import annotations

import json
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree
import pytest

from app.analysis.heading_detector import detect_structure
from app.formatting.engine import format_document
from app.formatting.toc import TocEntry, compute_page_numbers, roman_number
from app.template_loader import PROJECT_ROOT, TemplateLoadError, load_template


ROOT = Path(__file__).resolve().parents[1]
SAMPLES = ("sample-a-clean-heading-styles.docx", "sample-b-fake-headings-bold-only.docx",
           "sample-c-very-messy.docx", "sample-d-short-seminar-report.docx")
NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}


def _input(path: Path, *, typed_toc: bool = False, unsafe: bool = False) -> None:
    document = Document()
    document.add_paragraph("Example project title", style="Title")
    document.add_paragraph("Abstract", style="Heading 1")
    if typed_toc:
        document.add_paragraph("TABLE OF CONTENTS", style="Heading 1")
        line = document.add_paragraph("CHAPTER ONE: INTRODUCTION\t1")
        if unsafe:
            start = OxmlElement("w:bookmarkStart")
            start.set(qn("w:id"), "7")
            start.set(qn("w:name"), "unsafe_entry")
            line._p.insert(1, start)
    document.add_paragraph("CHAPTER ONE: INTRODUCTION", style="Heading 1")
    document.add_paragraph("1.1 Background", style="Heading 2")
    document.add_paragraph("Figure 1: A sample figure", style="Caption")
    document.add_paragraph("Table 1: A sample table", style="Caption")
    document.add_paragraph("REFERENCES", style="Heading 1")
    document.add_paragraph("APPENDIX A", style="Heading 1")
    document.add_paragraph("Body paragraph content remains in place.")
    document.save(path)


def _fake_pages(path: str) -> list[str]:
    return [
        "TABLE OF CONTENTS\nABSTRACT\nCHAPTER ONE: INTRODUCTION\n1.1 Background\nREFERENCES\nAPPENDIX A",
        "LIST OF FIGURES\nFigure 1: A sample figure",
        "LIST OF TABLES\nTable 1: A sample table",
        "Abstract",
        "CHAPTER ONE: INTRODUCTION\n1.1 Background",
        "Figure 1: A sample figure",
        "Table 1: A sample table\nREFERENCES\nAPPENDIX A",
    ]


def _xml(path: Path):
    with ZipFile(path) as archive:
        return etree.fromstring(archive.read("word/document.xml")), etree.fromstring(archive.read("word/styles.xml"))


def _texts(path: Path):
    document = Document(path)
    return [(paragraph.text, paragraph.style.name) for paragraph in document.paragraphs]


def test_template_has_toc_and_list_layouts_and_rejects_invalid_values(tmp_path):
    template = load_template("general-academic")
    assert template.table_of_contents.title_text == "TABLE OF CONTENTS"
    assert template.table_of_contents.levels_included == 3
    assert template.table_of_contents.include_front_matter is False
    assert template.list_of_figures.title_text == "LIST OF FIGURES"
    assert template.list_of_tables.title_text == "LIST OF TABLES"

    source = PROJECT_ROOT / "templates" / "general-academic.json"
    data = json.loads(source.read_text(encoding="utf-8"))
    data["table_of_contents"]["indent_per_level_cm"] = -1
    (tmp_path / "general-academic.json").write_text(json.dumps(data), encoding="utf-8")
    with pytest.raises(TemplateLoadError, match="indent_per_level_cm"):
        load_template("general-academic", templates_dir=tmp_path)


def test_page_number_mapping_ignores_contents_pages_and_formats_roman_and_decimal():
    entries = [
        TocEntry("Certification", 1, None, 1, "front", "_TocFormatly1"),
        TocEntry("CHAPTER ONE:\nINTRODUCTION", 1, None, 2, "heading", "_TocFormatly2"),
        TocEntry("References", 1, None, 8, "back", "_TocFormatly3"),
    ]
    pages = [
        "CERTIFICATION",  # front matter starts at printed i
        "TABLE OF CONTENTS\nCertification\nCHAPTER ONE: INTRODUCTION\nReferences",
        "LIST OF FIGURES", "CHAPTER ONE\nINTRODUCTION", "1.1 body", "REFERENCES",
    ]
    result = compute_page_numbers(entries, pages,
                                  main_body_text="CHAPTER ONE: INTRODUCTION",
                                  first_front_text="Certification",
                                  page_titles=["TABLE OF CONTENTS", "LIST OF FIGURES"])
    assert result.page_numbers == {
        "_TocFormatly1": "i", "_TocFormatly2": "1", "_TocFormatly3": "3",
    }
    assert result.missing == []
    assert roman_number(9) == "ix"


def test_fields_styles_bookmarks_and_cached_entries_are_written(tmp_path):
    source = tmp_path / "source.docx"
    output = tmp_path / "formatted.docx"
    _input(source)
    before = [text for text, _ in _texts(source)]

    result = format_document(source, "general-academic", output,
                             toc_pdf_text_provider=_fake_pages)

    assert result.counts.toc_generated is True
    assert result.counts.toc_entries >= 5
    assert result.counts.lists_generated == ["list_of_figures", "list_of_tables"]
    assert result.counts.toc_page_numbers == "computed"
    xml, styles = _xml(output)
    instructions = " ".join(xml.xpath(".//w:instrText/text()", namespaces=NS))
    assert 'TOC \\o "1-3" \\h \\z' in instructions
    assert 'TOC \\h \\z \\t "Formatly Figure Caption,1"' in instructions
    assert 'TOC \\h \\z \\t "Formatly Table Caption,1"' in instructions
    assert {node.get(qn("w:fldCharType")) for node in xml.xpath(".//w:fldChar", namespaces=NS)} >= {
        "begin", "separate", "end",
    }
    assert xml.xpath(".//w:hyperlink[@w:anchor]", namespaces=NS)
    assert xml.xpath(".//w:bookmarkStart[starts-with(@w:name, '_TocFormatly')]", namespaces=NS)
    assert xml.xpath(".//w:tabs/w:tab[@w:val='right'][@w:leader='dot']", namespaces=NS)
    names = styles.xpath(".//w:style/@w:styleId", namespaces=NS)
    assert {"FormatlyFigureCaption", "FormatlyTableCaption", "FormatlyFrontHeading", "FormatlyTOC"} <= set(names)
    assert [text for text, _ in _texts(source)] == [
        text for text, style in _texts(output)
        if style not in {"Formatly TOC"}
        and not (style == "Formatly Front Heading" and text in {
            "TABLE OF CONTENTS", "LIST OF FIGURES", "LIST OF TABLES",
        })
    ]
    output_doc = Document(output)
    assert any(p.text == "Abstract" and p.style.name == "Formatly Front Heading"
               for p in output_doc.paragraphs)
    assert any(p.text.startswith("Figure 1") and p.style.name == "Formatly Figure Caption"
               for p in output_doc.paragraphs)
    assert any(p.text.startswith("Table 1") and p.style.name == "Formatly Table Caption"
               for p in output_doc.paragraphs)


def test_typed_toc_is_replaced_when_safe_and_retained_when_protected(tmp_path):
    safe_source = tmp_path / "safe.docx"
    safe_output = tmp_path / "safe-output.docx"
    _input(safe_source, typed_toc=True)
    safe = format_document(safe_source, "general-academic", safe_output,
                           toc_pdf_text_provider=_fake_pages)
    assert "CHAPTER ONE: INTRODUCTION\t1" in safe.replaced_toc_lines

    unsafe_source = tmp_path / "unsafe.docx"
    unsafe_output = tmp_path / "unsafe-output.docx"
    _input(unsafe_source, typed_toc=True, unsafe=True)
    unsafe = format_document(unsafe_source, "general-academic", unsafe_output,
                             toc_pdf_text_provider=_fake_pages)
    assert unsafe.counts.toc_generated is False
    assert any("not safe to remove" in warning for warning in unsafe.warnings)
    assert sum(text == "TABLE OF CONTENTS" for text, _ in _texts(unsafe_output)) == 1


def test_generation_is_idempotent(tmp_path):
    source = tmp_path / "source.docx"
    first = tmp_path / "first.docx"
    second = tmp_path / "second.docx"
    _input(source)
    format_document(source, "general-academic", first, toc_pdf_text_provider=_fake_pages)
    format_document(first, "general-academic", second, toc_pdf_text_provider=_fake_pages)
    first_texts = _texts(first)
    second_texts = _texts(second)
    assert first_texts == second_texts
    assert len(first_texts) == len(second_texts)
    assert sum(text == "TABLE OF CONTENTS" for text, _ in second_texts) == 1
    assert any(style == "Formatly TOC" for _, style in second_texts)
    xml, _ = _xml(second)
    instructions = xml.xpath(".//w:instrText/text()", namespaces=NS)
    assert sum(instruction.startswith(" TOC ") for instruction in instructions) == 3
    assert {node.get(qn("w:fldCharType")) for node in xml.xpath(".//w:fldChar", namespaces=NS)} >= {
        "begin", "separate", "end",
    }


def test_typed_contents_page_number_forms_are_reported_and_body_is_preserved(tmp_path):
    source = tmp_path / "typed-contents.docx"
    output = tmp_path / "typed-contents-output.docx"
    document = Document()
    document.add_paragraph("Project title", style="Title")
    document.add_paragraph("Contents", style="Heading 1")
    typed_lines = [
        "Chapter 1:-Introduction5",
        "Chapter 2;-Background..... 7",
        "Chapter 3: Methods\t8",
        "Chapter 4: Results 9",
    ]
    for line in typed_lines:
        document.add_paragraph(line, style="Heading 1")
    document.add_paragraph("CHAPTER ONE: INTRODUCTION", style="Heading 1")
    document.add_paragraph("Body content after the typed contents remains.")
    document.save(source)

    result = format_document(source, "general-academic", output,
                             toc_pdf_text_provider=_fake_pages)

    assert result.replaced_toc_lines == typed_lines
    output_text = [text for text, _ in _texts(output)]
    assert "Body content after the typed contents remains." in output_text
    assert not any(line in output_text for line in typed_lines)


def test_pdf_page_number_pass_failure_is_reported(tmp_path):
    source = tmp_path / "source.docx"
    output = tmp_path / "output.docx"
    _input(source)
    calls = []

    def failed_provider(path):
        calls.append(path)
        raise TimeoutError("conversion timed out")

    result = format_document(source, "general-academic", output,
                             toc_pdf_text_provider=failed_provider)

    assert calls
    assert result.counts.toc_page_numbers == "pending-in-word"
    assert result.toc_pdf_path is None
    assert any("TimeoutError" in warning for warning in result.warnings)


@pytest.mark.parametrize("sample_name", SAMPLES[:3])
def test_samples_a_to_c_get_front_heading_and_caption_styles(tmp_path, sample_name):
    source = ROOT / "samples" / "messy" / sample_name
    if not source.is_file():
        pytest.skip(f"Optional sample file is missing: {sample_name}")
    output = tmp_path / f"{source.stem}-toc.docx"
    format_document(source, "general-academic", output,
                    toc_pdf_text_provider=_fake_pages)
    document = Document(output)
    assert "Formatly Front Heading" in {p.style.name for p in document.paragraphs}
    expected_styles = {
        "figure": "Formatly Figure Caption",
        "table": "Formatly Table Caption",
    }
    detected_captions = detect_structure(source).captions
    for caption in detected_captions:
        expected_style = expected_styles[caption.facts["caption_type"]]
        assert any(p.text == caption.text and p.style.name == expected_style
                   for p in document.paragraphs)


def test_sample_d_no_chapters_still_gets_a_contents_field_and_no_lists(tmp_path):
    source = ROOT / "samples" / "messy" / SAMPLES[3]
    if not source.is_file():
        pytest.skip("Optional sample D is missing")
    output = tmp_path / "sample-d-toc.docx"
    result = format_document(source, "general-academic", output,
                             toc_pdf_text_provider=_fake_pages)
    assert result.counts.toc_generated is True
    assert result.counts.lists_generated == []


def test_real_libreoffice_pdf_contains_cached_toc_if_available(tmp_path):
    from app.export.pdf_export import find_soffice
    if find_soffice() is None:
        pytest.skip("LibreOffice is unavailable")
    source = ROOT / "samples" / "messy" / SAMPLES[1]
    if not source.is_file():
        pytest.skip("Optional sample B is missing")
    output = tmp_path / "sample-b-real-toc.docx"
    result = format_document(source, "general-academic", output)
    assert result.toc_pdf_path is not None and result.toc_pdf_path.is_file()
    from pypdf import PdfReader
    texts = [page.extract_text() or "" for page in PdfReader(str(result.toc_pdf_path)).pages]
    joined = " ".join(texts).casefold()
    for chapter in detect_structure(source).chapters:
        assert " ".join(chapter.text.casefold().split()) in " ".join(joined.split())
