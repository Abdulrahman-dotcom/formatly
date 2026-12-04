"""Tests for template-driven, copy-based DOCX styling."""
from __future__ import annotations

import hashlib
from io import BytesIO
from pathlib import Path
import struct
import zlib
from zipfile import ZipFile
from lxml import etree

import pytest
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_COLOR_INDEX
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph

from app.analysis.heading_detector import detect_structure
from app.errors import FormatError
from app.formatting.engine import format_document, main
from app.template_loader import load_template


ROOT = Path(__file__).resolve().parents[1]
SAMPLE_NAMES = (
    "sample-a-clean-heading-styles.docx",
    "sample-b-fake-headings-bold-only.docx",
    "sample-c-very-messy.docx",
    "sample-d-short-seminar-report.docx",
)


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _body_text(document: Document) -> list[str]:
    values = []
    for child in document.element.body.iterchildren():
        if child.tag.endswith("}p"):
            from docx.text.paragraph import Paragraph
            values.append(Paragraph(child, document).text)
        elif child.tag.endswith("}tbl"):
            from docx.table import Table
            values.extend(cell.text for row in Table(child, document).rows for cell in row.cells)
    return values


@pytest.mark.parametrize("sample_name", SAMPLE_NAMES)
def test_real_samples_format_to_copy_and_preserve_text(tmp_path, sample_name):
    source = ROOT / "samples" / "messy" / sample_name
    if not source.is_file():
        pytest.skip(f"Optional sample file is missing: {sample_name}")
    original_hash = _sha(source)
    before = Document(source)
    before_text = _body_text(before)
    structure = detect_structure(source)
    output = tmp_path / f"{source.stem}-formatted.docx"

    result = format_document(source, "general-academic", output, toc_mode="keep")

    assert result.output_path == output
    assert output.is_file() and output.resolve() != source.resolve()
    assert _sha(source) == original_hash
    after = Document(output)
    after_text = _body_text(after)
    # Ignore empty paragraph layout and the line break used when a split
    # chapter title is merged, while preserving every text token and its order.
    assert " ".join(" ".join(before_text).split()) == " ".join(" ".join(after_text).split())
    assert result.counts.headings_level_1 == sum(h.level == 1 for h in structure.headings)
    assert result.counts.headings_level_2 == sum(h.level == 2 for h in structure.headings)
    assert result.counts.headings_level_3 == sum(h.level == 3 for h in structure.headings)
    # Detected front/back labels are intentionally Heading 1 in addition to the
    # detector's separately counted headings.
    formatted_heading_counts = {
        level: sum(p.style.name == f"Heading {level}" for p in after.paragraphs)
        for level in (1, 2, 3)
    }
    assert formatted_heading_counts[1] == (
        sum(h.level == 1 for h in structure.headings)
        + len(structure.back_matter)
    )
    assert formatted_heading_counts[2] == sum(h.level == 2 for h in structure.headings)
    assert formatted_heading_counts[3] == sum(h.level == 3 for h in structure.headings)
    # Phase 4 replaces the source's section layout with cover/front/body sections.
    assert len(after.sections) == 3
    template = load_template("general-academic")
    for section in after.sections:
        assert section.orientation == WD_ORIENT.PORTRAIT
        assert section.top_margin.cm == pytest.approx(template.margins_cm.top)
        assert section.bottom_margin.cm == pytest.approx(template.margins_cm.bottom)
        assert section.left_margin.cm == pytest.approx(template.margins_cm.left)
        assert section.right_margin.cm == pytest.approx(template.margins_cm.right)
        assert section.page_width.mm == pytest.approx(210, abs=0.1)
        assert section.page_height.mm == pytest.approx(297, abs=0.1)
    for heading in structure.headings:
        assert getattr(result.counts, f"headings_level_{heading.level}") >= 1
    if sample_name == "sample-c-very-messy.docx":
        for paragraph in after.paragraphs:
            if paragraph.text.strip().startswith("The system shall"):
                assert not paragraph.style.name.startswith("Heading")


def test_builtin_styles_take_all_style_settings_from_template(tmp_path):
    source = tmp_path / "basic.docx"
    document = Document()
    document.add_paragraph("A project title", style="Title")
    document.add_paragraph("CHAPTER ONE", style="Heading 1")
    document.add_paragraph("1.1 Background", style="Heading 2")
    document.add_paragraph("1.1.1 Detail", style="Heading 3")
    document.add_paragraph("Figure 1: Example", style="Caption")
    document.save(source)
    output = tmp_path / "styled.docx"

    format_document(source, "general-academic", output, toc_mode="keep")

    result = Document(output)
    template = load_template("general-academic")
    for name, settings in (("Heading 1", template.headings.level_1),
                           ("Heading 2", template.headings.level_2),
                           ("Heading 3", template.headings.level_3)):
        style = result.styles[name]
        assert style.font.name == settings.font_name
        assert style.font.size.pt == settings.font_size_pt
        assert style.font.bold == settings.bold
        assert style.font.italic == settings.italic
        assert style.paragraph_format.page_break_before == settings.page_break_before
        assert style.paragraph_format.alignment == {
            "left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
            "right": WD_ALIGN_PARAGRAPH.RIGHT, "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
        }[settings.alignment]
        assert style._element.rPr.rFonts.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia") == settings.font_name
        assert style._element.rPr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}color").get(
            "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val"
        ) == "000000"
    assert result.styles["Normal"].font.size.pt == template.body.font_size_pt
    assert result.styles["Caption"].font.size.pt == template.captions.font_size_pt
    front_heading = result.styles["Formatly Front Heading"]
    front_settings = template.headings.level_1
    assert front_heading.base_style.name == "Heading 1"
    assert front_heading.font.name == front_settings.font_name
    assert front_heading.font.size.pt == front_settings.font_size_pt
    assert front_heading.font.bold == front_settings.bold
    assert front_heading.font.italic == front_settings.italic
    assert front_heading.font.all_caps == front_settings.all_caps
    assert front_heading.paragraph_format.alignment == {
        "left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT, "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    }[front_settings.alignment]
    assert front_heading.paragraph_format.space_before.pt == front_settings.space_before_pt
    assert front_heading.paragraph_format.space_after.pt == front_settings.space_after_pt
    assert front_heading.paragraph_format.line_spacing == front_settings.line_spacing
    assert front_heading.paragraph_format.page_break_before == front_settings.page_break_before


def test_empty_image_only_and_field_only_heading_paragraphs_are_reset(tmp_path):
    source = tmp_path / "empty-heading-paragraphs.docx"
    output = tmp_path / "formatted.docx"
    document = Document()
    document.add_paragraph("Project Title")
    document.add_paragraph("CHAPTER ONE: INTRODUCTION", style="Heading 1")
    document.add_paragraph("   ", style="Heading 1")
    document.add_paragraph("Body text between the empty paragraphs.")

    def png_chunk(kind, data):
        return (struct.pack(">I", len(data)) + kind + data
                + struct.pack(">I", zlib.crc32(kind + data) & 0xFFFFFFFF))

    image_bytes = (
        b"\x89PNG\r\n\x1a\n"
        + png_chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0))
        + png_chunk(b"IDAT", zlib.compress(b"\x00\xff\xff\xff"))
        + png_chunk(b"IEND", b"")
    )
    image_paragraph = document.add_paragraph(style="Heading 1")
    image_paragraph.add_run().add_picture(BytesIO(image_bytes))
    document.add_paragraph("More body text.")

    field_paragraph = document.add_paragraph(style="Heading 2")
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "PAGE")
    field_paragraph._p.append(field)
    document.add_paragraph("Final body text.")
    original_text = [paragraph.text for paragraph in document.paragraphs]
    document.save(source)

    result = format_document(source, "general-academic", output, toc_mode="keep")

    formatted = Document(output)
    empty_paragraphs = [paragraph for paragraph in formatted.paragraphs
                        if not paragraph.text.strip()]
    assert len(empty_paragraphs) == 3
    assert all(paragraph.style.name == "Normal" for paragraph in empty_paragraphs)
    assert all(paragraph.paragraph_format.page_break_before is None
               for paragraph in empty_paragraphs)
    assert empty_paragraphs[0].paragraph_format.line_spacing == load_template(
        "general-academic"
    ).body.empty_paragraph_line_spacing
    assert result.counts.empty_paragraphs == 3
    assert any("Reset 3 empty or non-text Heading-style paragraph(s) to Normal"
               in warning for warning in result.warnings)
    assert [paragraph.text for paragraph in formatted.paragraphs] == original_text
    assert formatted.paragraphs[4]._p.xpath(".//w:drawing")
    assert formatted.paragraphs[6]._p.xpath(".//w:fldSimple")


def test_empty_heading_run_does_not_stack_with_next_chapter_break(tmp_path):
    source = tmp_path / "empty-heading-run.docx"
    output = tmp_path / "empty-heading-run-formatted.docx"
    document = Document()
    document.add_paragraph("CHAPTER 1: INTRODUCTION", style="Heading 1")
    document.add_paragraph("Body text before an empty-heading run.")
    for _ in range(3):
        document.add_paragraph("   ", style="Heading 1")
    document.add_paragraph("CHAPTER 2: METHODS", style="Heading 1")
    document.add_paragraph("Body text after the second chapter.")
    document.save(source)

    result = format_document(source, "general-academic", output, toc_mode="keep")

    formatted = Document(output)
    chapter = next(p for p in formatted.paragraphs if p.text == "CHAPTER 2: METHODS")
    assert chapter.paragraph_format.page_break_before is False
    assert sum(not p.text.strip() for p in formatted.paragraphs) == 3
    assert all(p.style.name == "Normal" for p in formatted.paragraphs if not p.text.strip())
    assert any("Disabled 1 redundant chapter page break" in warning
               for warning in result.warnings)


def test_cover_heading_styles_do_not_create_page_breaks(tmp_path):
    source = tmp_path / "cover-headings.docx"
    output = tmp_path / "cover-headings-formatted.docx"
    document = Document()
    cover_lines = (
        "A REPORT ON INDUSTRIAL TRAINING",
        "UNDERTAKEN AT",
        "NEUROAIDS LABORATORY",
        "COLLEGE OF MEDICINE",
        "UNIVERSITY COLLEGE",
        "BY",
        "SAMPLE STUDENT",
        "JUNE 2026",
    )
    for text in cover_lines:
        paragraph = document.add_paragraph(text, style="Heading 1")
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.runs[0].bold = True
    document.add_paragraph("CERTIFICATION", style="Heading 1")
    document.add_paragraph("CHAPTER 1: INTRODUCTION", style="Heading 1")
    document.add_paragraph("Report body text.")
    document.save(source)

    format_document(source, "general-academic", output, toc_mode="generate")

    formatted = Document(output)
    for paragraph in formatted.paragraphs[:len(cover_lines)]:
        assert paragraph.style.name == "Normal"
        assert paragraph.paragraph_format.page_break_before is not True
    certification = next(p for p in formatted.paragraphs if p.text == "CERTIFICATION")
    chapter = next(p for p in formatted.paragraphs if p.text == "CHAPTER 1: INTRODUCTION")
    assert certification.style.name == "Formatly Front Heading"
    assert chapter.style.name == "Heading 1"


def test_unexpected_engine_failure_carries_active_format_stage(tmp_path, monkeypatch):
    source = tmp_path / "input.docx"
    document = Document()
    document.add_paragraph("A short report")
    document.save(source)

    def fail_styles(*args, **kwargs):
        raise RuntimeError("unexpected style processing failure")

    monkeypatch.setattr("app.formatting.engine.apply_template_styles", fail_styles)
    with pytest.raises(FormatError, match="unexpected style processing failure") as error:
        format_document(source, "general-academic", tmp_path / "output.docx", toc_mode="keep")

    assert error.value.stage == "format"
    assert isinstance(error.value.__cause__, RuntimeError)


def test_sample_b_chapters_start_on_pages_without_changing_source_or_text(tmp_path):
    source = ROOT / "samples" / "messy" / "sample-b-fake-headings-bold-only.docx"
    if not source.is_file():
        pytest.skip("Optional sample file is missing: sample-b-fake-headings-bold-only.docx")
    original_hash = _sha(source)
    original_text = " ".join(" ".join(_body_text(Document(source))).split())
    structure = detect_structure(source)
    assert structure.chapters
    output = tmp_path / "sample-b-chapter-breaks.docx"
    template = load_template("general-academic")

    format_document(source, "general-academic", output, toc_mode="keep")

    formatted = Document(output)
    assert _sha(source) == original_hash
    assert " ".join(" ".join(_body_text(formatted)).split()) == original_text
    normalized_chapter_texts = [
        "".join(character for character in chapter.text.casefold() if character.isalnum())
        for chapter in structure.chapters
    ]
    chapter_paragraphs = []
    for chapter_text in normalized_chapter_texts:
        matches = [paragraph for paragraph in formatted.paragraphs
                   if paragraph.style.name == "Heading 1"
                   and chapter_text in "".join(
                       character for character in paragraph.text.casefold() if character.isalnum()
                   )]
        assert len(matches) == 1
        chapter_paragraphs.append(matches[0])

    assert template.headings.level_1.page_break_before is True
    first_chapter = chapter_paragraphs[0]
    # The first chapter is already started by the main-body nextPage section.
    assert first_chapter.paragraph_format.page_break_before is False
    carrier = first_chapter._p.getprevious()
    assert carrier is not None and carrier.tag == qn("w:p")
    ppr = carrier.find(qn("w:pPr"))
    section_properties = ppr.find(qn("w:sectPr")) if ppr is not None else None
    section_type = section_properties.find(qn("w:type")) if section_properties is not None else None
    assert section_type is not None
    assert section_type.get(qn("w:val")) == "nextPage"

    for paragraph in chapter_paragraphs[1:]:
        assert paragraph.paragraph_format.page_break_before is template.headings.level_1.page_break_before


def test_body_direct_font_is_cleared_while_emphasis_is_preserved(tmp_path):
    source = tmp_path / "body.docx"
    doc = Document()
    doc.add_paragraph("CHAPTER ONE", style="Heading 1")
    doc.add_paragraph("This paragraph gives ordinary context before the detailed body text begins.")
    paragraph = doc.add_paragraph()
    bold = paragraph.add_run("Bold ")
    bold.bold = True
    bold.underline = True
    bold.font.superscript = True
    bold.font.highlight_color = WD_COLOR_INDEX.YELLOW
    bold.font.name = "Arial"
    bold.font.size = Pt(20)
    paragraph.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.line_spacing = 2
    paragraph.paragraph_format.space_after = Pt(18)
    paragraph.paragraph_format.first_line_indent = Pt(24)
    italic = paragraph.add_run(
        "italic text continues here in an ordinary sentence that is part of a body paragraph."
    )
    italic.italic = True
    italic.font.color.rgb = __import__("docx").shared.RGBColor(255, 0, 0)
    expected_text = (
        "Bold italic text continues here in an ordinary sentence that is part of a body paragraph."
    )
    doc.save(source)
    output = tmp_path / "body-formatted.docx"

    format_document(source, "general-academic", output, toc_mode="keep")

    formatted = Document(output)
    paragraph = next(p for p in formatted.paragraphs if p.text == expected_text)
    assert paragraph.text == expected_text
    assert paragraph.runs[0].bold is True
    assert paragraph.runs[0].underline is True
    assert paragraph.runs[0].font.superscript is True
    assert paragraph.runs[0].font.highlight_color == WD_COLOR_INDEX.YELLOW
    assert paragraph.runs[0].font.name is None
    assert paragraph.runs[1].italic is True
    assert paragraph.runs[1].font.name is None
    assert paragraph.paragraph_format.alignment is None
    assert paragraph.paragraph_format.line_spacing is None
    assert paragraph.paragraph_format.space_after is None
    assert paragraph.paragraph_format.first_line_indent is None

    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    with ZipFile(output) as archive:
        document_xml = etree.fromstring(archive.read("word/document.xml"))
    body_paragraph = next(
        p for p in document_xml.findall(".//w:body/w:p", ns)
        if "".join(p.itertext()) == expected_text
    )
    runs = body_paragraph.findall(".//w:r", ns)
    assert len(runs) == 2
    for run in runs:
        rpr = run.find("w:rPr", ns)
        if rpr is not None:
            for direct_property in ("rFonts", "sz", "szCs", "color"):
                assert rpr.find(f"w:{direct_property}", ns) is None
    run0_rpr = runs[0].find("w:rPr", ns)
    assert run0_rpr.find("w:b", ns) is not None
    assert run0_rpr.find("w:u", ns) is not None
    assert run0_rpr.find("w:vertAlign", ns) is not None
    assert run0_rpr.find("w:highlight", ns) is not None
    run1_rpr = runs[1].find("w:rPr", ns)
    assert run1_rpr.find("w:i", ns) is not None


def test_short_bold_centered_first_paragraph_keeps_template_font_as_title(tmp_path):
    source = tmp_path / "centered-title.docx"
    doc = Document()
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title.add_run("Bold title")
    title_run.bold = True
    title_run.font.name = "Arial"
    doc.save(source)
    output = tmp_path / "centered-title-formatted.docx"
    template = load_template("general-academic")

    format_document(source, "general-academic", output, toc_mode="keep")

    formatted_title = Document(output).paragraphs[0]
    assert formatted_title.text == "Bold title"
    assert formatted_title.runs[0].font.name == template.body.font_name


def test_body_run_xml_has_no_font_overrides_and_style_has_no_theme_fonts(tmp_path):
    source = tmp_path / "theme-fonts.docx"
    doc = Document()
    doc.add_paragraph("CHAPTER ONE", style="Heading 1")
    doc.add_paragraph("1.1 Background", style="Heading 2")
    doc.add_paragraph("1.1.1 Details", style="Heading 3")
    body = doc.add_paragraph()
    emphasized = body.add_run("Plain body text with emphasis")
    emphasized.bold = True
    emphasized.underline = True
    emphasized.font.superscript = True
    emphasized.font.highlight_color = WD_COLOR_INDEX.YELLOW
    italicized = body.add_run(" and italic")
    italicized.italic = True
    relation_id = doc.part.relate_to("https://example.com", RT.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), relation_id)
    linked_run = OxmlElement("w:r")
    linked_rpr = OxmlElement("w:rPr")
    linked_rfonts = OxmlElement("w:rFonts")
    linked_rfonts.set(qn("w:ascii"), "Arial")
    linked_rpr.append(linked_rfonts)
    linked_run.append(linked_rpr)
    linked_text = OxmlElement("w:t")
    linked_text.text = " linked text"
    linked_run.append(linked_text)
    hyperlink.append(linked_run)
    body._p.append(hyperlink)
    doc.save(source)
    output = tmp_path / "theme-fonts-formatted.docx"
    template = load_template("general-academic")

    format_document(source, "general-academic", output, toc_mode="keep")

    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    with ZipFile(output) as archive:
        styles_xml = etree.fromstring(archive.read("word/styles.xml"))
        document_xml = etree.fromstring(archive.read("word/document.xml"))
        settings_xml = etree.fromstring(archive.read("word/settings.xml"))
    configured_fonts = {
        "Normal": template.body.font_name,
        "Heading1": template.headings.level_1.font_name,
        "Heading2": template.headings.level_2.font_name,
        "Heading3": template.headings.level_3.font_name,
        "Caption": template.body.font_name,
    }
    for style_id, font_name in configured_fonts.items():
        style = styles_xml.find(f"w:style[@w:styleId='{style_id}']", ns)
        style_fonts = style.find("w:rPr/w:rFonts", ns)
        for attribute in ("ascii", "hAnsi", "eastAsia", "cs"):
            assert style_fonts.get(f"{{{ns['w']}}}{attribute}") == font_name
        for theme_attribute in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
            assert style_fonts.get(f"{{{ns['w']}}}{theme_attribute}") is None
    defaults_fonts = styles_xml.find("w:docDefaults/w:rPrDefault/w:rPr/w:rFonts", ns)
    for theme_attribute in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        assert defaults_fonts.get(f"{{{ns['w']}}}{theme_attribute}") is None

    target_text = ("CHAPTER ONE", "1.1 Background", "1.1.1 Details", "Plain body text")
    checked = 0
    for paragraph in document_xml.findall(".//w:body/w:p", ns):
        text = "".join(paragraph.itertext())
        if not any(fragment in text for fragment in target_text):
            continue
        checked += 1
        for run in paragraph.findall(".//w:r", ns):
            rpr = run.find("w:rPr", ns)
            if rpr is not None:
                for direct_property in ("rFonts", "sz", "szCs", "color"):
                    assert rpr.find(f"w:{direct_property}", ns) is None
    assert checked == 4
    formatted_body = next(p for p in document_xml.findall(".//w:body/w:p", ns)
                          if "Plain body text" in "".join(p.itertext()))
    link = formatted_body.find("w:hyperlink", ns)
    assert link is not None
    assert "linked text" in "".join(link.itertext())
    link_rpr = link.find(".//w:r/w:rPr", ns)
    assert link_rpr is None or all(link_rpr.find(f"w:{name}", ns) is None
                                   for name in ("rFonts", "sz", "szCs", "color"))
    emphasis_run = formatted_body.find("w:r", ns)
    emphasis_rpr = emphasis_run.find("w:rPr", ns)
    assert emphasis_rpr.find("w:b", ns) is not None
    assert emphasis_rpr.find("w:u", ns) is not None
    assert emphasis_rpr.find("w:vertAlign", ns) is not None
    assert emphasis_rpr.find("w:highlight", ns) is not None
    italic_run = formatted_body.findall("w:r", ns)[1]
    assert italic_run.find("w:rPr/w:i", ns) is not None

    for level in (1, 2, 3):
        style = styles_xml.find(f"w:style[@w:styleId='Heading{level}']", ns)
        ppr = style.find("w:pPr", ns)
        assert ppr.find("w:keepNext", ns) is not None
        assert ppr.find("w:keepLines", ns) is not None
        assert ppr.find("w:spacing", ns).get(f"{{{ns['w']}}}line") == "240"
        color = style.find("w:rPr/w:color", ns)
        assert color.get(f"{{{ns['w']}}}val") == "000000"
        for color_theme_attribute in ("themeColor", "themeShade", "themeTint"):
            assert color.get(f"{{{ns['w']}}}{color_theme_attribute}") is None

    compatibility = settings_xml.findall("w:compat/w:compatSetting", ns)
    mode_settings = [setting for setting in compatibility
                     if setting.get(f"{{{ns['w']}}}name") == "compatibilityMode"]
    assert len(mode_settings) == 1
    assert mode_settings[0].get(f"{{{ns['w']}}}uri") == "http://schemas.microsoft.com/office/word"
    assert mode_settings[0].get(f"{{{ns['w']}}}val") == "15"

    caption = styles_xml.find("w:style[@w:styleId='Caption']", ns)
    caption_color = caption.find("w:rPr/w:color", ns)
    assert caption_color.get(f"{{{ns['w']}}}val") == "000000"
    for color_theme_attribute in ("themeColor", "themeShade", "themeTint"):
        assert caption_color.get(f"{{{ns['w']}}}{color_theme_attribute}") is None
    normal_color = styles_xml.find("w:style[@w:styleId='Normal']/w:rPr/w:color", ns)
    assert normal_color.get(f"{{{ns['w']}}}val") == "000000"


def test_body_effective_font_is_selected_by_normal_style(tmp_path):
    source = tmp_path / "effective-font.docx"
    doc = Document()
    doc.add_paragraph("Normal style supplies this body font.")
    doc.save(source)
    output = tmp_path / "effective-font-formatted.docx"
    template = load_template("general-academic")

    format_document(source, "general-academic", output, toc_mode="keep")

    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    with ZipFile(output) as archive:
        styles_xml = etree.fromstring(archive.read("word/styles.xml"))
        document_xml = etree.fromstring(archive.read("word/document.xml"))
    body_paragraph = next(p for p in document_xml.findall(".//w:body/w:p", ns)
                          if "Normal style supplies" in "".join(p.itertext()))
    assert Document(output).paragraphs[0].style.name == "Normal"
    normal = styles_xml.find("w:style[@w:styleId='Normal']/w:rPr/w:rFonts", ns)
    assert normal.get(f"{{{ns['w']}}}ascii") == template.body.font_name


def test_cover_and_title_only_receive_template_font_name(tmp_path):
    source = tmp_path / "cover.docx"
    doc = Document()
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title.add_run("Project Title")
    title_run.bold = True
    title_run.font.size = Pt(22)
    cover = doc.add_paragraph()
    cover_run = cover.add_run("BY")
    cover_run.italic = True
    cover_run.font.size = Pt(17)
    doc.add_paragraph("ABSTRACT")
    doc.add_paragraph("This abstract contains enough ordinary words to make body text.")
    doc.save(source)
    output = tmp_path / "cover-formatted.docx"

    format_document(source, "general-academic", output, toc_mode="keep")

    formatted = Document(output)
    title_after, cover_after = formatted.paragraphs[:2]
    assert title_after.runs[0].font.name == "Times New Roman"
    assert title_after.runs[0].bold is True
    assert title_after.runs[0].font.size.pt == 22
    assert title_after.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert cover_after.runs[0].font.name == "Times New Roman"
    assert cover_after.runs[0].italic is True
    assert cover_after.runs[0].font.size.pt == 17


def test_split_chapter_title_is_merged_with_break_and_counted(tmp_path):
    source = tmp_path / "split.docx"
    doc = Document()
    doc.add_paragraph("CHAPTER ONE")
    title = doc.add_paragraph("INTRODUCTION")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph("This is a longer paragraph that contains ordinary body text.")
    doc.save(source)
    output = tmp_path / "split-formatted.docx"

    result = format_document(source, "general-academic", output, toc_mode="keep")

    formatted = Document(output)
    assert len(formatted.paragraphs) == 2
    assert formatted.paragraphs[0].text == "CHAPTER ONE\nINTRODUCTION"
    assert formatted.paragraphs[0].style.name == "Heading 1"
    assert result.counts.merged_chapter_titles == 1


def test_paragraph_with_image_is_not_deleted_or_reformatted(tmp_path):
    source = tmp_path / "image.docx"
    doc = Document()
    paragraph = doc.add_paragraph()
    paragraph.add_run("Before ")
    # A minimal valid PNG payload is embedded by python-docx.
    import base64
    from io import BytesIO
    from docx.shared import Inches
    png = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/pL8AAAAASUVORK5CYII=")
    paragraph.add_run().add_picture(BytesIO(png), width=Inches(0.1))
    paragraph.add_run(" After")
    doc.save(source)
    output = tmp_path / "image-formatted.docx"

    result = format_document(source, "general-academic", output, toc_mode="keep")

    formatted = Document(output)
    assert len(formatted.paragraphs) == 1
    assert formatted.paragraphs[0]._p.xpath(".//w:drawing")
    assert any("unsupported Word content" in warning for warning in result.warnings)


def test_template_consumers_format_references_code_and_equations(tmp_path):
    source = tmp_path / "complex-template-consumers.docx"
    doc = Document()
    doc.add_paragraph("REFERENCES", style="Heading 1")
    doc.add_paragraph("Author, A. (2026). A long reference entry.")
    doc.add_paragraph("APPENDIX A", style="Heading 1")
    code_style = doc.styles.add_style("Code Listing", 1)
    code = doc.add_paragraph("print('hello')", style=code_style)
    equation = doc.add_paragraph("Equation")
    o_math = OxmlElement("m:oMath")
    equation._p.append(o_math)
    doc.save(source)

    output = tmp_path / "complex-template-consumers-formatted.docx"
    result = format_document(source, "general-academic", output, toc_mode="keep")
    formatted = Document(output)

    template = load_template("general-academic")
    reference = next(p for p in formatted.paragraphs
                     if p.text.startswith("Author, A."))
    assert reference.paragraph_format.line_spacing == template.references.line_spacing
    assert abs(reference.paragraph_format.first_line_indent.cm
               + template.references.hanging_indent_cm) < 0.01
    code_after = next(p for p in formatted.paragraphs if p.text == "print('hello')")
    assert code_after.runs[0].font.name == template.code_listing.font_name
    assert code_after.runs[0].font.size.pt == template.code_listing.font_size_pt
    equation_after = next(p for p in formatted.paragraphs if p.text == "Equation")
    assert equation_after.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert result.counts.reference_paragraphs == 1
    assert result.counts.code_listing_paragraphs == 1
    assert result.counts.equation_paragraphs == 1


def test_table_text_is_preserved_and_uses_template_spacing(tmp_path):
    source = tmp_path / "table.docx"
    doc = Document()
    table = doc.add_table(rows=1, cols=1)
    paragraph = table.cell(0, 0).paragraphs[0]
    paragraph.add_run("Cell text").bold = True
    paragraph.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.save(source)
    output = tmp_path / "table-formatted.docx"

    result = format_document(source, "general-academic", output, toc_mode="keep")

    cell_paragraph = Document(output).tables[0].cell(0, 0).paragraphs[0]
    template = load_template("general-academic")
    assert cell_paragraph.text == "Cell text"
    assert cell_paragraph.runs[0].bold is True
    assert cell_paragraph.runs[0].font.name == template.body.font_name
    assert cell_paragraph.runs[0].font.size.pt == template.body.font_size_pt
    assert cell_paragraph.paragraph_format.line_spacing == template.tables.line_spacing
    assert cell_paragraph.paragraph_format.space_after.pt == template.tables.space_after_pt
    assert cell_paragraph.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert result.counts.table_cells == 1


def test_formatting_is_idempotent_for_heading_styles(tmp_path):
    source = tmp_path / "idempotent.docx"
    doc = Document()
    doc.add_paragraph("A title", style="Title")
    doc.add_paragraph("CHAPTER ONE", style="Heading 1")
    doc.add_paragraph("1.1 Background", style="Heading 2")
    doc.add_paragraph("Body paragraph with several ordinary words in it.")
    doc.save(source)
    first = tmp_path / "first.docx"
    second = tmp_path / "second.docx"

    format_document(source, "general-academic", first, toc_mode="keep")
    format_document(first, "general-academic", second, toc_mode="keep")

    assert _body_text(Document(first)) == _body_text(Document(second))
    assert [p.style.name for p in Document(first).paragraphs] == [
        p.style.name for p in Document(second).paragraphs
    ]


@pytest.mark.parametrize(("filename", "message"), [
    ("missing.docx", "File not found"),
    ("wrong.txt", ".docx"),
    ("empty.docx", "empty"),
])
def test_friendly_input_errors(tmp_path, filename, message):
    source = tmp_path / filename
    if filename == "empty.docx":
        source.write_bytes(b"")
    with pytest.raises((ValueError, FileNotFoundError), match=message):
        format_document(source, "general-academic", tmp_path / "out.docx", toc_mode="keep")


def test_damaged_file_and_unknown_template_have_friendly_errors(tmp_path):
    damaged = tmp_path / "damaged.docx"
    damaged.write_bytes(b"not a zip file")
    with pytest.raises(ValueError, match="could not be opened as a Word document"):
        format_document(damaged, "general-academic", tmp_path / "out.docx", toc_mode="keep")
    valid = tmp_path / "valid.docx"
    Document().save(valid)
    with pytest.raises(ValueError, match="not found"):
        format_document(valid, "missing-template", tmp_path / "out.docx")


def test_cli_prints_counts_warnings_and_output_path(tmp_path, capsys):
    source = tmp_path / "cli.docx"
    doc = Document()
    doc.add_paragraph("Some body text.")
    doc.save(source)
    output = tmp_path / "cli-output.docx"

    assert main([str(source), "--template", "general-academic", "--output", str(output)]) == 0

    captured = capsys.readouterr()
    assert "Headings: level 1:" in captured.out
    assert "Output:" in captured.out
    assert output.is_file()


def _add_manual_page_break(paragraph, break_type="page"):
    run = paragraph.add_run()
    page_break = OxmlElement("w:br")
    if break_type is not None:
        page_break.set(qn("w:type"), break_type)
    run._r.append(page_break)
    return page_break


def _break_paragraphs_before_heading1(document):
    children = list(document.element.body.iterchildren())
    result = []
    for index, child in enumerate(children):
        if not child.tag.endswith("}p"):
            continue
        paragraph = Paragraph(child, document)
        if not paragraph._p.xpath(".//w:br[@w:type='page'] | .//w:br[not(@w:type)]"):
            continue
        for following in children[index + 1:]:
            if following.tag.endswith("}tbl"):
                break
            if not following.tag.endswith("}p"):
                continue
            candidate = Paragraph(following, document)
            if not candidate.text.strip():
                continue
            if candidate.style.name == "Heading 1" and candidate.style.paragraph_format.page_break_before:
                result.append(paragraph)
            break
    return result


def _base_page_break_document():
    document = Document()
    document.add_paragraph("This body paragraph gives context before the chapter starts.")
    return document


@pytest.mark.parametrize("break_type", ["page", None])
def test_break_only_paragraph_before_heading1_is_removed_and_text_preserved(tmp_path, break_type):
    source = tmp_path / "break-before-heading.docx"
    document = _base_page_break_document()
    break_paragraph = document.add_paragraph()
    _add_manual_page_break(break_paragraph, break_type)
    document.add_paragraph("CHAPTER ONE")
    document.save(source)
    before_words = " ".join(" ".join(_body_text(Document(source))).split())
    output = tmp_path / "formatted.docx"

    result = format_document(source, "general-academic", output, toc_mode="keep")

    formatted = Document(output)
    assert result.counts.redundant_page_breaks_removed == 1
    assert any("Removed 1 redundant manual page break" in warning for warning in result.warnings)
    assert not _break_paragraphs_before_heading1(formatted)
    assert " ".join(" ".join(_body_text(formatted)).split()) == before_words


def test_break_is_removed_across_empty_paragraph_gap_before_heading1(tmp_path):
    source = tmp_path / "break-with-gap.docx"
    document = _base_page_break_document()
    break_paragraph = document.add_paragraph()
    _add_manual_page_break(break_paragraph)
    document.add_paragraph()
    document.add_paragraph()
    document.add_paragraph("CHAPTER ONE")
    document.save(source)
    output = tmp_path / "formatted.docx"

    result = format_document(source, "general-academic", output, toc_mode="keep")

    assert result.counts.redundant_page_breaks_removed == 1
    assert not _break_paragraphs_before_heading1(Document(output))


def test_trailing_break_in_text_paragraph_is_removed_but_text_remains(tmp_path):
    source = tmp_path / "trailing-break.docx"
    document = _base_page_break_document()
    text_paragraph = document.add_paragraph("This paragraph ends before the chapter heading.")
    _add_manual_page_break(text_paragraph)
    document.add_paragraph("CHAPTER ONE")
    document.save(source)
    output = tmp_path / "formatted.docx"

    result = format_document(source, "general-academic", output, toc_mode="keep")

    formatted = Document(output)
    text_after = next(p for p in formatted.paragraphs if p.text.startswith("This paragraph ends"))
    assert result.counts.redundant_page_breaks_removed == 1
    assert text_after.text == "This paragraph ends before the chapter heading."
    assert not text_after._p.xpath(".//w:br")


@pytest.mark.parametrize("target_kind", ["heading2", "body", "caption", "table"])
def test_break_is_kept_before_non_heading1_content(tmp_path, target_kind):
    source = tmp_path / f"kept-{target_kind}.docx"
    document = Document()
    document.add_paragraph("CHAPTER ONE", style="Heading 1")
    document.add_paragraph("This body paragraph separates the chapter from the next item.")
    break_paragraph = document.add_paragraph()
    _add_manual_page_break(break_paragraph)
    if target_kind == "heading2":
        document.add_paragraph("1.1 Background", style="Heading 2")
    elif target_kind == "body":
        document.add_paragraph("This is another ordinary body paragraph with enough words.")
    elif target_kind == "caption":
        document.add_paragraph("Figure 1: Example caption")
    else:
        document.add_table(rows=1, cols=1).cell(0, 0).text = "Table content"
    document.save(source)
    output = tmp_path / "formatted.docx"

    result = format_document(source, "general-academic", output, toc_mode="keep")

    formatted = Document(output)
    assert result.counts.redundant_page_breaks_removed == 0
    assert len(_break_paragraphs_before_heading1(formatted)) == 0
    retained = next(p for p in formatted.paragraphs if p._p.xpath(".//w:br"))
    assert retained._p.xpath(".//w:br")


@pytest.mark.parametrize("protected_kind", ["section", "bookmark", "comment"])
def test_break_paragraph_with_protected_structure_is_kept_but_break_removed(tmp_path, protected_kind):
    source = tmp_path / f"protected-{protected_kind}.docx"
    document = _base_page_break_document()
    break_paragraph = document.add_paragraph()
    _add_manual_page_break(break_paragraph)
    if protected_kind == "section":
        ppr = break_paragraph._p.get_or_add_pPr()
        ppr.append(OxmlElement("w:sectPr"))
    elif protected_kind == "bookmark":
        bookmark_start = OxmlElement("w:bookmarkStart")
        bookmark_start.set(qn("w:id"), "42")
        bookmark_start.set(qn("w:name"), "keepThisParagraph")
        bookmark_end = OxmlElement("w:bookmarkEnd")
        bookmark_end.set(qn("w:id"), "42")
        break_paragraph._p.append(bookmark_start)
        break_paragraph._p.append(bookmark_end)
    else:
        comment_start = OxmlElement("w:commentRangeStart")
        comment_start.set(qn("w:id"), "7")
        comment_end = OxmlElement("w:commentRangeEnd")
        comment_end.set(qn("w:id"), "7")
        break_paragraph._p.append(comment_start)
        break_paragraph._p.append(comment_end)
    document.add_paragraph("CHAPTER ONE")
    document.save(source)
    output = tmp_path / "formatted.docx"

    result = format_document(source, "general-academic", output, toc_mode="keep")

    formatted = Document(output)
    preserved = next(p for p in formatted.paragraphs
                     if p._p.xpath(".//w:sectPr | .//w:bookmarkStart | .//w:commentRangeStart"))
    assert result.counts.redundant_page_breaks_removed == 1
    assert not preserved._p.xpath(".//w:br")
    assert preserved._p.xpath(".//w:sectPr | .//w:bookmarkStart | .//w:commentRangeStart")


def test_page_break_inside_table_cell_is_kept(tmp_path):
    source = tmp_path / "table-break.docx"
    document = Document()
    document.add_paragraph("CHAPTER ONE", style="Heading 1")
    table_paragraph = document.add_table(rows=1, cols=1).cell(0, 0).paragraphs[0]
    _add_manual_page_break(table_paragraph)
    document.add_paragraph("This ordinary body paragraph follows the table.")
    document.save(source)
    output = tmp_path / "formatted.docx"

    result = format_document(source, "general-academic", output, toc_mode="keep")

    formatted = Document(output)
    cell_paragraph = formatted.tables[0].cell(0, 0).paragraphs[0]
    assert result.counts.redundant_page_breaks_removed == 0
    assert cell_paragraph._p.xpath(".//w:br")


@pytest.mark.parametrize("sample_name", [SAMPLE_NAMES[1], SAMPLE_NAMES[2]])
def test_samples_b_and_c_have_no_break_paragraph_before_heading1(tmp_path, sample_name):
    source = ROOT / "samples" / "messy" / sample_name
    if not source.is_file():
        pytest.skip(f"Optional sample file is missing: {sample_name}")
    output = tmp_path / f"{source.stem}-formatted.docx"

    format_document(source, "general-academic", output, toc_mode="keep")

    assert not _break_paragraphs_before_heading1(Document(output))


def test_redundant_page_break_removal_is_idempotent(tmp_path):
    source = tmp_path / "idempotent-break.docx"
    document = _base_page_break_document()
    _add_manual_page_break(document.add_paragraph())
    document.add_paragraph("CHAPTER ONE")
    document.save(source)
    first = tmp_path / "first.docx"
    second = tmp_path / "second.docx"

    first_result = format_document(source, "general-academic", first, toc_mode="keep")
    second_result = format_document(first, "general-academic", second, toc_mode="keep")

    assert first_result.counts.redundant_page_breaks_removed == 1
    assert second_result.counts.redundant_page_breaks_removed == 0
    assert _body_text(Document(first)) == _body_text(Document(second))
    assert not _break_paragraphs_before_heading1(Document(second))
