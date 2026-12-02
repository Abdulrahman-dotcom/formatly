"""Phase 4 section and page-numbering tests using DOCX package XML."""
from __future__ import annotations

import json
import posixpath
from pathlib import Path
from zipfile import ZipFile

from lxml import etree
import pytest
from docx import Document
from docx.enum.section import WD_SECTION

import app.formatting.engine as engine_module
from app.analysis.heading_detector import detect_structure
from app.formatting.engine import format_document
from app.template_loader import PROJECT_ROOT, load_template


ROOT = Path(__file__).resolve().parents[1]
SAMPLES = (
    "sample-a-clean-heading-styles.docx",
    "sample-b-fake-headings-bold-only.docx",
    "sample-c-very-messy.docx",
    "sample-d-short-seminar-report.docx",
)
NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "rel": "http://schemas.openxmlformats.org/package/2006/relationships"}


def _document_paragraph_tokens(path: Path) -> list[str]:
    with ZipFile(path) as archive:
        xml = etree.fromstring(archive.read("word/document.xml"))
    paragraphs = xml.findall(".//w:body//w:p", NS)
    word_ns = f"{{{NS['w']}}}"
    text_by_paragraph = []
    for paragraph in paragraphs:
        pieces = []
        for node in paragraph.iter():
            if node.tag == f"{word_ns}t":
                pieces.append(node.text or "")
            elif node.tag in {f"{word_ns}br", f"{word_ns}cr", f"{word_ns}tab"}:
                pieces.append(" ")
        text_by_paragraph.append("".join(pieces))
    return [token for text in text_by_paragraph for token in text.split()]


def _xml_block_text(blocks) -> str:
    """Read block text in order, treating Word line breaks as spaces."""
    word_ns = f"{{{NS['w']}}}"
    pieces = []
    for block in blocks:
        for node in block.iter():
            if node.tag == f"{word_ns}t":
                pieces.append(node.text or "")
            elif node.tag in {f"{word_ns}br", f"{word_ns}cr", f"{word_ns}tab"}:
                pieces.append(" ")
    return " ".join("".join(pieces).split())


def _section_properties(document_xml):
    body = document_xml.find("w:body", NS)
    props = body.findall("w:p/w:pPr/w:sectPr", NS)
    final = body.find("w:sectPr", NS)
    if final is not None:
        props.append(final)
    return props


def _read_package(path: Path):
    with ZipFile(path) as archive:
        document_xml = etree.fromstring(archive.read("word/document.xml"))
        relationships = etree.fromstring(archive.read("word/_rels/document.xml.rels"))
        parts = {name: archive.read(name) for name in archive.namelist()
                 if name.startswith("word/footer") or name.startswith("word/header")}
    return document_xml, relationships, parts


def _part_for_reference(reference, relationships, parts):
    relationship_id = reference.get(f"{{{NS['r']}}}id")
    relation = next(item for item in relationships.findall("rel:Relationship", NS)
                    if item.get("Id") == relationship_id)
    target = relation.get("Target").lstrip("/")
    part_name = target if target.startswith("word/") else posixpath.normpath(posixpath.join("word", target))
    return part_name, etree.fromstring(parts[part_name])


def _page_fields(xml) -> int:
    return sum("PAGE" in (instruction.text or "").upper()
               for instruction in xml.findall(".//w:instrText", NS))


def _assert_real_page_field(xml):
    assert _page_fields(xml) == 1
    assert xml.xpath(".//w:t/text()", namespaces=NS) == ["1"]
    assert {item.get(f"{{{NS['w']}}}fldCharType")
            for item in xml.findall(".//w:fldChar", NS)} == {"begin", "separate", "end"}
    field_runs = [run for run in xml.findall(".//w:r", NS)
                  if run.find("w:fldChar", NS) is not None
                  or run.find("w:instrText", NS) is not None
                  or run.find("w:t", NS) is not None]
    for run in field_runs:
        rpr = run.find("w:rPr", NS)
        assert rpr.find("w:rFonts", NS).get(f"{{{NS['w']}}}ascii") == "Times New Roman"
        assert rpr.find("w:sz", NS).get(f"{{{NS['w']}}}val") == "24"


def _detector_counts(path: Path):
    structure = detect_structure(path)
    return (
        len(structure.chapters),
        tuple(sum(heading.level == level for heading in structure.headings) for level in (1, 2, 3)),
        len(structure.front_matter), len(structure.back_matter), len(structure.captions),
    )


def _sample(sample_name):
    source = ROOT / "samples" / "messy" / sample_name
    if not source.is_file():
        pytest.skip(f"Optional sample file is missing: {sample_name}")
    return source


@pytest.mark.parametrize("sample_name", SAMPLES[:3])
def test_samples_a_to_c_have_cover_front_and_body_sections_with_numbering(tmp_path, sample_name):
    source = _sample(sample_name)
    output = tmp_path / f"{source.stem}-sections.docx"
    template = load_template("general-academic")

    result = format_document(source, "general-academic", output, toc_mode="keep")

    document_xml, relationships, parts = _read_package(output)
    sections = _section_properties(document_xml)
    assert len(sections) == 3
    assert result.counts.sections_created == 3
    assert result.counts.section_numbering == [False, True, True]
    first_footer = _part_for_reference(
        sections[0].find("w:footerReference", NS), relationships, parts,
    )[1]
    assert _page_fields(first_footer) == 0
    for index, expected_format in ((1, "lowerRoman"), (2, "decimal")):
        page_number = sections[index].find("w:pgNumType", NS)
        assert page_number.get(f"{{{NS['w']}}}fmt") == expected_format
        assert page_number.get(f"{{{NS['w']}}}start") == "1"
        footer_name, footer_xml = _part_for_reference(
            sections[index].find("w:footerReference", NS), relationships, parts,
        )
        _assert_real_page_field(footer_xml)
        assert footer_name
    footer_parts = [
        _part_for_reference(section.find("w:footerReference", NS), relationships, parts)[0]
        for section in sections
    ]
    assert len(set(footer_parts)) == 3

    for section in sections:
        title_page = section.find("w:titlePg", NS)
        assert title_page is None or title_page.get(f"{{{NS['w']}}}val") in {"0", "false"}
        page_size = section.find("w:pgSz", NS)
        margins = section.find("w:pgMar", NS)
        assert int(page_size.get(f"{{{NS['w']}}}w")) == 11906
        assert int(page_size.get(f"{{{NS['w']}}}h")) == 16838
        # Word stores margins as twips: cm / 2.54 inches per cm * 1440 twips per inch.
        assert int(margins.get(f"{{{NS['w']}}}top")) == pytest.approx(template.margins_cm.top / 2.54 * 1440, abs=2)
        assert int(margins.get(f"{{{NS['w']}}}bottom")) == pytest.approx(template.margins_cm.bottom / 2.54 * 1440, abs=2)
        assert int(margins.get(f"{{{NS['w']}}}left")) == pytest.approx(template.margins_cm.left / 2.54 * 1440, abs=2)
        assert int(margins.get(f"{{{NS['w']}}}right")) == pytest.approx(template.margins_cm.right / 2.54 * 1440, abs=2)


@pytest.mark.parametrize("sample_name", SAMPLES)
def test_samples_preserve_text_detector_counts_and_section_idempotence(tmp_path, sample_name):
    source = _sample(sample_name)
    output = tmp_path / f"{source.stem}-formatted.docx"
    second = tmp_path / f"{source.stem}-formatted-again.docx"
    before_tokens = _document_paragraph_tokens(source)
    before_counts = _detector_counts(source)

    first_result = format_document(source, "general-academic", output, toc_mode="keep")
    second_result = format_document(output, "general-academic", second, toc_mode="keep")

    assert first_result.counts.sections_created == 3
    assert second_result.counts.sections_created == 3
    assert len(Document(output).sections) == len(Document(second).sections) == 3
    assert _document_paragraph_tokens(output) == before_tokens
    after_counts = _detector_counts(output)
    second_counts = _detector_counts(second)
    if sample_name == SAMPLES[3]:
        # Formatting gives these level-1 paragraphs real Heading 1 styles, which
        # Phase 1 correctly classifies as chapters in the formatted document.
        assert after_counts[0] == 4
        assert after_counts[0] == after_counts[1][0]
        assert after_counts[1:] == before_counts[1:]
    else:
        assert after_counts == before_counts
    assert second_counts == after_counts


@pytest.mark.parametrize("sample_name", SAMPLES)
def test_sample_section_breaks_do_not_stack_page_breaks_or_empty_carriers(tmp_path, sample_name):
    source = _sample(sample_name)
    output = tmp_path / f"{source.stem}-no-blank-pages.docx"

    format_document(source, "general-academic", output, toc_mode="keep")

    document_xml, _, _ = _read_package(output)
    assert not document_xml.xpath(
        ".//w:body/w:p[w:pPr/w:sectPr and .//w:br[@w:type='page']]", namespaces=NS,
    )
    body = document_xml.find("w:body", NS)
    children = list(body)
    for index, child in enumerate(children):
        if child.tag != f"{{{NS['w']}}}p" or child.find("w:pPr/w:sectPr", NS) is None:
            continue
        section_type = child.find("w:pPr/w:sectPr/w:type", NS)
        assert section_type.get(f"{{{NS['w']}}}val") == "nextPage"
        following = children[index + 1]
        if following.tag == f"{{{NS['w']}}}p":
            following_text = "".join(following.xpath(".//w:t/text()", namespaces=NS)).strip()
            assert following_text, "An empty paragraph was inserted after a section-break carrier."


@pytest.mark.parametrize("sample_name", SAMPLES[:3])
def test_sample_section_breaks_precede_front_matter_and_first_chapter(tmp_path, sample_name):
    source = _sample(sample_name)
    structure = detect_structure(source)
    output = tmp_path / f"{source.stem}-boundaries.docx"

    format_document(source, "general-academic", output, toc_mode="keep")

    document_xml, _, _ = _read_package(output)
    body = document_xml.find("w:body", NS)
    children = list(body)
    carrier_indexes = [index for index, child in enumerate(children)
                       if child.tag == f"{{{NS['w']}}}p"
                       and child.find("w:pPr/w:sectPr", NS) is not None]
    assert len(carrier_indexes) == 2
    expected_front = structure.front_matter[0].title.strip()
    expected_chapter = structure.chapters[0].text.strip()
    following_texts = ["".join(children[index + 1].xpath(".//w:t/text()", namespaces=NS)).strip()
                       for index in carrier_indexes]
    assert expected_front.casefold() in following_texts[0].casefold()
    assert expected_chapter.split(":", 1)[0].casefold() in following_texts[1].casefold()
    for index in carrier_indexes:
        page_break_before = children[index + 1].find("w:pPr/w:pageBreakBefore", NS)
        assert page_break_before is not None
        assert page_break_before.get(f"{{{NS['w']}}}val") in {"0", "false"}


def test_sample_d_sections_cover_abstract_and_main_body_from_xml(tmp_path):
    source = _sample(SAMPLES[3])
    structure = detect_structure(source)
    output = tmp_path / "sample-d-section-ranges.docx"

    format_document(source, "general-academic", output, toc_mode="keep")

    document_xml, _, _ = _read_package(output)
    body = document_xml.find("w:body", NS)
    children = list(body)
    carrier_indexes = [index for index, child in enumerate(children)
                       if child.tag == f"{{{NS['w']}}}p"
                       and child.find("w:pPr/w:sectPr", NS) is not None]
    assert len(carrier_indexes) == 2

    cover_blocks = children[:carrier_indexes[0] + 1]
    front_blocks = children[carrier_indexes[0] + 1:carrier_indexes[1] + 1]
    body_blocks = [child for child in children[carrier_indexes[1] + 1:]
                   if child.tag != f"{{{NS['w']}}}sectPr"]
    cover_text = _xml_block_text(cover_blocks).casefold()
    front_text = _xml_block_text(front_blocks).casefold()
    main_text = _xml_block_text(body_blocks).casefold()

    assert structure.title.casefold() in cover_text
    assert "abstract" in front_text
    assert "introduction" in main_text
    assert "references" in main_text


def _write_custom_template(tmp_path, *, show_cover=False, number_position="bottom-center",
                           main_start_at=None, front_format=None, main_format=None):
    template_path = PROJECT_ROOT / "templates" / "general-academic.json"
    data = json.loads(template_path.read_text(encoding="utf-8"))
    data["front_matter"]["show_number_on_cover"] = show_cover
    data["main_body"]["number_position"] = number_position
    if main_start_at is not None:
        data["main_body"]["start_at"] = main_start_at
    if front_format is not None:
        data["front_matter"]["page_number_format"] = front_format
    if main_format is not None:
        data["main_body"]["page_number_format"] = main_format
    custom_dir = tmp_path / "templates"
    custom_dir.mkdir(exist_ok=True)
    (custom_dir / "general-academic.json").write_text(
        json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8",
    )
    load_template("general-academic", templates_dir=custom_dir)
    return custom_dir


def _basic_front_body_document(path: Path):
    document = Document()
    document.add_paragraph("Project Title")
    document.add_paragraph("ABSTRACT")
    document.add_paragraph("This abstract contains enough words to be body content.")
    document.add_paragraph("CHAPTER ONE")
    document.add_paragraph("This is the first chapter body paragraph with ordinary words.")
    document.save(path)


def test_no_front_matter_creates_cover_and_main_body_sections(tmp_path):
    source = tmp_path / "no-front.docx"
    document = Document()
    document.add_paragraph("Project Title")
    document.add_paragraph("CHAPTER ONE")
    document.add_paragraph("This chapter contains enough ordinary body text.")
    document.save(source)
    output = tmp_path / "no-front-output.docx"

    result = format_document(source, "general-academic", output, toc_mode="keep")

    assert result.counts.sections_created == 2
    assert result.counts.section_numbering == [False, True]
    assert len(Document(output).sections) == 2


def test_no_cover_starts_with_front_matter_then_main_body(tmp_path):
    source = tmp_path / "no-cover.docx"
    document = Document()
    document.add_paragraph("ABSTRACT")
    document.add_paragraph("This abstract contains enough words to be body content.")
    document.add_paragraph("CHAPTER ONE")
    document.add_paragraph("This chapter contains enough ordinary body text.")
    document.save(source)
    output = tmp_path / "no-cover-output.docx"

    result = format_document(source, "general-academic", output, toc_mode="keep")

    assert result.counts.sections_created == 2
    assert result.counts.section_numbering == [True, True]
    formatted = Document(output)
    assert len(formatted.sections) == 2
    assert formatted.paragraphs[0].paragraph_format.page_break_before is False


def test_table_before_boundary_remains_in_previous_section(tmp_path):
    source = tmp_path / "table-before-boundary.docx"
    document = Document()
    document.add_paragraph("Project Title")
    document.add_table(rows=1, cols=1).cell(0, 0).text = "Cover table content"
    document.add_paragraph("ABSTRACT")
    document.add_paragraph("This abstract contains enough words to be body content.")
    document.add_paragraph("CHAPTER ONE")
    document.add_paragraph("This chapter contains enough ordinary body text.")
    document.save(source)
    output = tmp_path / "table-before-boundary-output.docx"

    result = format_document(source, "general-academic", output, toc_mode="keep")

    document_xml, _, _ = _read_package(output)
    children = list(document_xml.find("w:body", NS))
    carrier_index = next(index for index, child in enumerate(children)
                         if child.tag == f"{{{NS['w']}}}p"
                         and child.find("w:pPr/w:sectPr", NS) is not None)
    assert result.counts.sections_created == 3
    assert children[carrier_index - 1].tag == f"{{{NS['w']}}}tbl"
    assert "ABSTRACT" in "".join(children[carrier_index + 1].xpath(".//w:t/text()", namespaces=NS))


def test_no_main_body_heading_keeps_one_section_and_warns(tmp_path, monkeypatch):
    source = tmp_path / "no-main-heading.docx"
    document = Document()
    document.add_paragraph("A plain paragraph with ordinary sentence text and no heading.")
    document.add_paragraph("Another ordinary body paragraph with more text.")
    document.save(source)
    output = tmp_path / "no-main-output.docx"
    from app.analysis.structure import DocumentStructure
    monkeypatch.setattr(engine_module, "detect_structure", lambda path: DocumentStructure(
        title="A plain paragraph", cover_lines=1, cover_page_lines=["A plain paragraph"],
    ))

    result = format_document(source, "general-academic", output, toc_mode="keep")

    assert result.counts.sections_created == 1
    assert len(Document(output).sections) == 1
    assert any("No main body heading" in warning for warning in result.warnings)
    document_xml, relationships, parts = _read_package(output)
    footer_ref = _section_properties(document_xml)[0].find("w:footerReference", NS)
    _, footer_xml = _part_for_reference(footer_ref, relationships, parts)
    fields = [instruction.text for instruction in footer_xml.findall(".//w:instrText", NS)]
    assert " IF " in fields
    assert fields.count(" PAGE ") == 2


def test_existing_sections_and_footer_text_are_replaced_but_header_text_survives(tmp_path):
    source = tmp_path / "existing-sections.docx"
    document = Document()
    document.add_paragraph("Project Title")
    document.add_paragraph("ABSTRACT")
    document.add_paragraph("This abstract contains enough words to be body content.")
    document.add_section(WD_SECTION.NEW_PAGE)
    document.sections[0].header.paragraphs[0].text = "Existing header"
    document.sections[0].footer.paragraphs[0].text = "Old footer text"
    document.add_paragraph("CHAPTER ONE")
    document.add_paragraph("This chapter contains enough ordinary body text.")
    document.save(source)
    output = tmp_path / "existing-sections-output.docx"

    result = format_document(source, "general-academic", output, toc_mode="keep")

    assert result.counts.sections_created == 3
    assert len(Document(output).sections) == 3
    assert any("Existing footer text was replaced" in warning for warning in result.warnings)
    assert all("Old footer text" not in section.footer._element.xml
               for section in Document(output).sections)
    assert "Existing header" in Document(output).sections[0].header._element.xml


def test_two_existing_section_breaks_and_three_footers_use_product_plan(tmp_path):
    source = tmp_path / "three-source-sections.docx"
    output = tmp_path / "three-product-sections.docx"
    document = Document()
    document.add_paragraph("Project Title")
    document.add_section(WD_SECTION.NEW_PAGE)
    document.add_paragraph("CERTIFICATION")
    document.add_paragraph("This report was reviewed and certified by the supervisor.")
    document.add_section(WD_SECTION.NEW_PAGE)
    document.add_paragraph("CHAPTER ONE: INTRODUCTION")
    document.add_paragraph("This chapter introduces the report.")
    for index, section in enumerate(document.sections, 1):
        section.footer.is_linked_to_previous = False
        section.footer.paragraphs[0].text = f"Source footer {index}"
    document.save(source)

    result = format_document(source, "general-academic", output, toc_mode="keep")

    formatted = Document(output)
    assert result.counts.sections_created == 3
    assert len(formatted.sections) == 3
    assert all(f"Source footer {index}" not in section.footer._element.xml
               for index, section in enumerate(formatted.sections, 1))
    document_xml, relationships, parts = _read_package(output)
    sections = _section_properties(document_xml)
    footers = [
        _part_for_reference(section.find("w:footerReference", NS), relationships, parts)[0]
        for section in sections
    ]
    assert len(set(footers)) == 3
    assert _page_fields(_part_for_reference(
        sections[0].find("w:footerReference", NS), relationships, parts,
    )[1]) == 0
    assert all(_page_fields(_part_for_reference(
        section.find("w:footerReference", NS), relationships, parts,
    )[1]) == 1 for section in sections[1:])


def test_show_number_on_cover_adds_front_format_page_field(tmp_path, monkeypatch):
    custom_dir = _write_custom_template(tmp_path, show_cover=True)
    monkeypatch.setattr(engine_module, "load_template", lambda template_id: load_template(
        template_id, templates_dir=custom_dir,
    ))
    source = tmp_path / "cover-number.docx"
    _basic_front_body_document(source)
    output = tmp_path / "cover-number-output.docx"

    result = format_document(source, "general-academic", output, toc_mode="keep")

    document_xml, relationships, parts = _read_package(output)
    cover_ref = _section_properties(document_xml)[0].find("w:footerReference", NS)
    _, cover_footer = _part_for_reference(cover_ref, relationships, parts)
    assert result.counts.section_numbering[0] is True
    _assert_real_page_field(cover_footer)
    assert _section_properties(document_xml)[0].find("w:pgNumType", NS).get(
        f"{{{NS['w']}}}fmt") == "lowerRoman"


@pytest.mark.parametrize(("position", "part_kind", "alignment"), [
    ("bottom-right", "footer", "right"),
    ("top-center", "header", "center"),
])
def test_template_number_position_controls_part_and_alignment(tmp_path, monkeypatch,
                                                               position, part_kind, alignment):
    custom_dir = _write_custom_template(tmp_path, number_position=position)
    monkeypatch.setattr(engine_module, "load_template", lambda template_id: load_template(
        template_id, templates_dir=custom_dir,
    ))
    source = tmp_path / f"position-{part_kind}.docx"
    _basic_front_body_document(source)
    output = tmp_path / f"position-{part_kind}-output.docx"

    format_document(source, "general-academic", output, toc_mode="keep")

    document_xml, relationships, parts = _read_package(output)
    section = _section_properties(document_xml)[-1]
    reference = section.find(f"w:{part_kind}Reference", NS)
    _, part_xml = _part_for_reference(reference, relationships, parts)
    assert _page_fields(part_xml) == 1
    paragraphs = part_xml.findall("w:p", NS)
    assert paragraphs
    assert paragraphs[-1].find("w:pPr/w:jc", NS).get(f"{{{NS['w']}}}val") == alignment
    opposite_kind = "header" if part_kind == "footer" else "footer"
    opposite_ref = section.find(f"w:{opposite_kind}Reference", NS)
    if opposite_ref is not None:
        _, opposite_xml = _part_for_reference(opposite_ref, relationships, parts)
        assert _page_fields(opposite_xml) == 0


def test_main_body_numbering_start_comes_from_template(tmp_path, monkeypatch):
    custom_dir = _write_custom_template(tmp_path, main_start_at=7)
    monkeypatch.setattr(engine_module, "load_template", lambda template_id: load_template(
        template_id, templates_dir=custom_dir,
    ))
    source = tmp_path / "start-at-seven.docx"
    _basic_front_body_document(source)
    output = tmp_path / "start-at-seven-output.docx"

    format_document(source, "general-academic", output, toc_mode="keep")

    document_xml, _, _ = _read_package(output)
    main_section = _section_properties(document_xml)[-1]
    page_number = main_section.find("w:pgNumType", NS)
    assert page_number.get(f"{{{NS['w']}}}start") == "7"


@pytest.mark.parametrize(("format_name", "word_format"), [
    ("upper-roman", "upperRoman"),
    ("lower-letter", "lowerLetter"),
    ("upper-letter", "upperLetter"),
])
def test_template_number_formats_map_to_word_pgnumtype(tmp_path, monkeypatch,
                                                       format_name, word_format):
    custom_dir = _write_custom_template(tmp_path, main_format=format_name)
    monkeypatch.setattr(engine_module, "load_template", lambda template_id: load_template(
        template_id, templates_dir=custom_dir,
    ))
    source = tmp_path / f"format-{format_name}.docx"
    _basic_front_body_document(source)
    output = tmp_path / f"format-{format_name}-output.docx"

    format_document(source, "general-academic", output, toc_mode="keep")

    document_xml, _, _ = _read_package(output)
    main_section = _section_properties(document_xml)[-1]
    assert main_section.find("w:pgNumType", NS).get(f"{{{NS['w']}}}fmt") == word_format
