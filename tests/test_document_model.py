from __future__ import annotations

from collections import Counter
from hashlib import sha256
from io import BytesIO

import pytest
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.shared import Inches, Pt

from app.analysis.document_model import (
    ParagraphModel,
    TableModel,
    analyze_document,
)


def _png_bytes(color: tuple[int, int, int]) -> bytes:
    import struct
    import zlib

    def chunk(name: bytes, data: bytes) -> bytes:
        return (struct.pack(">I", len(data)) + name + data
                + struct.pack(">I", zlib.crc32(name + data) & 0xFFFFFFFF))

    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0))
        + chunk(b"IDAT", zlib.compress(b"\x00" + bytes(color)))
        + chunk(b"IEND", b"")
    )


def _add_hyperlink(document, paragraph, text: str, target: str) -> None:
    relationship_id = document.part.relate_to(target, RT.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), relationship_id)
    run = OxmlElement("w:r")
    text_node = OxmlElement("w:t")
    text_node.text = text
    run.append(text_node)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)


def _add_complex_content(paragraph) -> None:
    control = OxmlElement("w:sdt")
    content = OxmlElement("w:sdtContent")
    run = OxmlElement("w:r")
    text = OxmlElement("w:t")
    text.text = "Controlled text"
    run.append(text)
    content.append(run)
    control.append(content)
    paragraph._p.append(control)

    equation = OxmlElement("m:oMath")
    math_run = OxmlElement("m:r")
    math_text = OxmlElement("m:t")
    math_text.text = "x"
    math_run.append(math_text)
    equation.append(math_run)
    paragraph._p.append(equation)


def _make_document(path):
    document = Document()
    document.core_properties.title = "Structural Inventory Fixture"
    document.core_properties.author = "Test Author"
    document.add_paragraph("A sample report")
    document.add_paragraph("CHAPTER 1: INTRODUCTION", style="Heading 1")
    document.add_paragraph("Ordinary body paragraph.")
    document.add_paragraph("1.1 Repeated section title", style="Heading 2")
    document.add_paragraph("1.1.1 Scope", style="Heading 3")
    document.add_paragraph("1.1 Repeated section title", style="Heading 2")

    inferred = document.add_paragraph("1.2 Inferred section title")
    inferred.runs[0].bold = True
    document.add_paragraph("This paragraph provides context for the inferred heading.")
    ambiguous = document.add_paragraph(
        "A detailed heading candidate that is ambiguous"
    )
    ambiguous.runs[0].bold = True
    ambiguous.alignment = WD_ALIGN_PARAGRAPH.LEFT

    bullet = document.add_paragraph("Bullet item", style="List Bullet")
    numbered = document.add_paragraph("Numbered item", style="List Number")
    numbered.paragraph_format.left_indent = Inches(0.5)
    numbered.paragraph_format.first_line_indent = Inches(-0.2)
    numbered.paragraph_format.space_before = Pt(3)
    numbered.paragraph_format.space_after = Pt(7)
    numbered.paragraph_format.line_spacing = 1.5
    numbered.paragraph_format.page_break_before = True

    first_image = document.add_paragraph()
    first_image.add_run().add_picture(BytesIO(_png_bytes((255, 0, 0))), width=Inches(1))
    document.add_paragraph("Figure 1: First image", style="Caption")

    table = document.add_table(rows=3, cols=3)
    table.style = "Table Grid"
    table.cell(0, 0).text = "Merged header"
    table.cell(0, 0).merge(table.cell(0, 1))
    table.cell(0, 2).text = "Other header"
    table.cell(1, 2).text = "Vertical merge"
    table.cell(1, 2).merge(table.cell(2, 2))
    table.cell(1, 0).text = "Cell A"
    table.cell(1, 1).text = "Cell B"
    table.cell(2, 0).text = "Cell C"
    table.cell(2, 1).text = "Cell D"
    header = OxmlElement("w:tblHeader")
    table.rows[0]._tr.get_or_add_trPr().append(header)
    table.cell(2, 0).paragraphs[0].add_run().add_picture(
        BytesIO(_png_bytes((0, 0, 255))), width=Inches(0.5)
    )
    document.add_paragraph("Table 1: Sample results", style="Caption")

    hyperlink = document.add_paragraph("Link: ")
    _add_hyperlink(document, hyperlink, "external reference", "https://example.test")
    document.add_paragraph("Unsupported fixture anchor")
    _add_complex_content(document.paragraphs[-1])

    section = document.add_section(WD_SECTION.NEW_PAGE)
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = section.page_height, section.page_width
    section.header.paragraphs[0].text = "Landscape header"
    section.footer.paragraphs[0].text = "Landscape footer"
    document.add_paragraph("Second section body.")
    document.save(path)


def _walk(elements):
    for element in elements:
        yield element
        if isinstance(element, TableModel):
            for cell in element.cells:
                yield from _walk(cell.elements)


def test_document_model_inventory_relationships_and_source_immutability(tmp_path):
    path = tmp_path / "structural-fixture.docx"
    _make_document(path)
    source_hash = sha256(path.read_bytes()).hexdigest()

    model = analyze_document(path, original_filename="student-report.docx")
    second_model = analyze_document(path, original_filename="student-report.docx")

    assert model.document_id == source_hash
    assert model.original_filename == "student-report.docx"
    assert model.to_dict() == second_model.to_dict()
    assert len({element.element_id for element in _walk(model.elements)}) == len(
        list(_walk(model.elements))
    )
    assert sha256(path.read_bytes()).hexdigest() == source_hash

    paragraphs = [item for item in _walk(model.elements) if isinstance(item, ParagraphModel)]
    assert model.info.paragraph_count == len(paragraphs)
    assert model.info.table_count == 1
    assert model.info.image_count == 2
    assert model.info.section_count == 2
    assert model.info.metadata.title == "Structural Inventory Fixture"
    assert model.sections[0].orientation == "portrait"
    assert model.sections[1].orientation == "landscape"
    assert model.sections[1].page_width_emu > model.sections[1].page_height_emu
    assert any("Landscape header" in story.paragraph_texts for story in model.stories)
    assert any("Landscape footer" in story.paragraph_texts for story in model.stories)

    repeated = [item for item in paragraphs if item.text == "1.1 Repeated section title"]
    assert len(repeated) == 2
    assert repeated[0].element_id != repeated[1].element_id
    assert [item.source_position for item in model.elements] == sorted(
        item.source_position for item in model.elements
    )

    headings = [item for item in model.headings if item.text == "1.1 Repeated section title"]
    assert len(headings) == 2
    assert headings[0].source == "explicit"
    chapter = next(item for item in model.headings if item.text.startswith("CHAPTER 1"))
    level_two = headings[0]
    assert level_two.parent_heading_id == chapter.element_id
    assert level_two.element_id in chapter.child_heading_ids
    inferred_heading = next(item for item in model.headings
                            if item.text == "1.2 Inferred section title")
    assert inferred_heading.source == "inferred"
    assert any(item.ambiguous for item in model.headings)

    list_paragraphs = {item.text: item for item in paragraphs}
    assert list_paragraphs["Bullet item"].numbering.kind == "bulleted"
    assert list_paragraphs["Numbered item"].numbering.kind == "numbered"
    assert list_paragraphs["Numbered item"].left_indent_emu is not None
    assert list_paragraphs["Numbered item"].first_line_indent_emu is not None
    assert list_paragraphs["Numbered item"].space_before_emu is not None
    assert list_paragraphs["Numbered item"].page_break_before is True

    table = next(item for item in model.elements if isinstance(item, TableModel))
    assert (table.row_count, table.column_count) == (3, 3)
    assert table.header_rows == (0,)
    assert any(cell.grid_span == 2 for cell in table.cells)
    assert {cell.vertical_merge for cell in table.cells} >= {"restart", "continue"}
    assert any(cell.table_cell_id for cell in model.images)

    figure = next(item for item in model.captions if item.category == "figure")
    table_caption = next(item for item in model.captions if item.category == "table")
    assert figure.associated_object_id == model.images[0].element_id
    assert figure.relationship_confidence >= 0.6
    assert table_caption.associated_object_id == table.element_id
    assert all(image.relationship_id and image.target_part for image in model.images)
    assert all(image.pixel_width == 1 and image.pixel_height == 1 for image in model.images)

    links = [item for paragraph in paragraphs for item in paragraph.hyperlinks]
    assert len(links) == 1
    assert links[0].target == "https://example.test"
    assert links[0].is_external is True
    object_kinds = Counter(item.kind for item in model.other_objects)
    assert object_kinds["hyperlink"] == 1
    assert object_kinds["drawing"] >= 2
    assert object_kinds["content_control"] == 1
    assert object_kinds["equation"] == 1
    assert next(item for item in model.other_objects
                if item.kind == "equation").status == "unsupported"
    assert any(relation.relationship_type.endswith("/image") for relation in model.relationships)
    assert any(part.category == "media" for part in model.package_parts)


def test_simple_document_model_counts_and_json_serialization(tmp_path):
    path = tmp_path / "simple.docx"
    document = Document()
    document.add_paragraph("First paragraph.")
    document.add_paragraph("Second paragraph.")
    document.save(path)

    model = analyze_document(path)

    assert model.info.paragraph_count == 2
    assert model.info.table_count == 0
    assert model.info.image_count == 0
    assert [element.text for element in model.elements] == [
        "First paragraph.", "Second paragraph.",
    ]
    assert model.to_dict()["info"]["document_id"] == model.document_id


@pytest.mark.parametrize(
    ("filename", "content", "message"),
    [
        ("not-a-docx.txt", b"not a docx", r"\.docx"),
        ("damaged.docx", b"not a zip", "could not be opened"),
    ],
)
def test_document_model_rejects_invalid_inputs(tmp_path, filename, content, message):
    path = tmp_path / filename
    path.write_bytes(content)

    with pytest.raises((ValueError, FileNotFoundError), match=message):
        analyze_document(path)
