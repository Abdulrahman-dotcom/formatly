from __future__ import annotations

from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree
import pytest
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph

from app.analysis.heading_detector import detect_structure
from app.analysis.reader import read_document
from app.formatting.engine import format_document
from app.template_loader import load_template


ROOT = Path(__file__).resolve().parents[1]
REAL_DOCUMENT = ROOT / "samples" / "messy" / "Olanrewaju Fatiah report_072924.docx"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
HEADING_STYLES = ("Heading 1", "Heading 2", "Heading 3")
_WORD_STYLE_IDS = {
    "Heading 1": "Heading1",
    "Heading 2": "Heading2",
    "Heading 3": "Heading3",
    "Caption": "Caption",
}


def _sample_document(path: Path) -> None:
    document = Document()
    document.add_paragraph("A Study of Example Systems", style="Title")
    document.add_paragraph("CHAPTER ONE: INTRODUCTION", style="Heading 1")
    document.add_paragraph("This project introduces the topic.")
    document.add_paragraph("1.1 Background of the Study", style="Heading 2")
    document.add_paragraph("Background details are kept unchanged.")
    document.add_paragraph("1.1.1 Scope of the Study", style="Heading 3")
    document.add_paragraph("The project scope is stated here.")
    document.add_paragraph("Figure 1: Example system", style="Caption")
    document.save(path)


def _edit_package(source: Path, destination: Path, edit,
                  part_name: str = "word/styles.xml") -> None:
    with ZipFile(source) as source_zip, ZipFile(destination, "w", ZIP_DEFLATED) as output_zip:
        for item in source_zip.infolist():
            contents = source_zip.read(item.filename)
            if item.filename == part_name:
                root = etree.fromstring(contents)
                edit(root)
                contents = etree.tostring(
                    root, xml_declaration=True, encoding="UTF-8", standalone=True
                )
            output_zip.writestr(item, contents)


def _remove_style_definitions(*names: str, only_normal: bool = False):
    style_ids = {_WORD_STYLE_IDS.get(name, name) for name in names}

    def edit(root) -> None:
        for style in list(root.findall(qn("w:style"))):
            name = style.find(qn("w:name"))
            style_name = name.get(qn("w:val")) if name is not None else None
            style_id = style.get(qn("w:styleId"))
            if (only_normal and style.get(qn("w:styleId")) != "Normal"
                    or not only_normal and (
                        style_id in style_ids or (style_name or "").casefold()
                        in {value.casefold() for value in names}
                    )):
                root.remove(style)
    return edit


def _strip_styles(source: Path, destination: Path, *names: str, only_normal: bool = False) -> None:
    _edit_package(source, destination,
                  _remove_style_definitions(*names, only_normal=only_normal))


def _normalized_text(document: Document) -> str:
    values = []

    def add_table(table) -> None:
        for row in table.rows:
            for cell in row.cells:
                values.extend(paragraph.text for paragraph in cell.paragraphs)
                for nested in cell.tables:
                    add_table(nested)

    for child in document.element.body.iterchildren():
        if child.tag == qn("w:p"):
            values.append(Paragraph(child, document).text)
        elif child.tag == qn("w:tbl"):
            from docx.table import Table
            add_table(Table(child, document))
    return " ".join(" ".join(values).split())


def _heading_counts(structure) -> tuple[int, int, int]:
    return tuple(sum(heading.level == level for heading in structure.headings)
                 for level in (1, 2, 3))


def test_missing_heading_and_caption_definitions_format_and_preserve_counts(tmp_path):
    complete = tmp_path / "complete.docx"
    sparse = tmp_path / "missing-builtins.docx"
    output = tmp_path / "formatted.docx"
    _sample_document(complete)
    _strip_styles(complete, sparse, *HEADING_STYLES, "Caption")
    before = Document(sparse)
    expected_text = _normalized_text(before)
    source_structure = detect_structure(sparse)
    assert _heading_counts(source_structure) == (1, 1, 1)

    result = format_document(sparse, "general-academic", output, toc_mode="keep")

    formatted = Document(output)
    assert _normalized_text(formatted) == expected_text
    assert _heading_counts(detect_structure(output)) == _heading_counts(source_structure)
    assert _heading_counts(result.structure) == _heading_counts(source_structure)
    for level in (1, 2, 3):
        assert any(p.style.name == f"Heading {level}" for p in formatted.paragraphs)
    assert formatted.paragraphs[-1].style.name == "Formatly Figure Caption"


def test_styles_part_with_only_normal_is_repaired(tmp_path):
    complete = tmp_path / "complete.docx"
    sparse = tmp_path / "normal-only.docx"
    output = tmp_path / "formatted.docx"
    _sample_document(complete)
    _strip_styles(complete, sparse, only_normal=True)

    format_document(sparse, "general-academic", output, toc_mode="keep")

    formatted = Document(output)
    for level in (1, 2, 3):
        style = formatted.styles[f"Heading {level}"]
        assert style.style_id == f"Heading{level}"
        assert style.base_style.name == "Normal"
        assert style.next_paragraph_style.name == "Normal"
        assert style.quick_style
        assert style.priority == 8 + level
        assert style._element.pPr.find(qn("w:outlineLvl")).get(qn("w:val")) == str(level - 1)
    assert formatted.styles["Caption"].style_id == "Caption"


def test_undefined_paragraph_style_id_does_not_break_detection_or_formatting(tmp_path):
    complete = tmp_path / "complete.docx"
    source = tmp_path / "unknown-style-reference.docx"
    output = tmp_path / "formatted.docx"
    _sample_document(complete)

    def edit(root) -> None:
        paragraphs = root.findall(f".//{{{W_NS}}}p")
        ppr = paragraphs[1].find(qn("w:pPr"))
        if ppr is None:
            ppr = etree.SubElement(paragraphs[1], qn("w:pPr"))
        pstyle = ppr.find(qn("w:pStyle"))
        if pstyle is None:
            pstyle = etree.SubElement(ppr, qn("w:pStyle"))
        pstyle.set(qn("w:val"), "StyleThatDoesNotExist")

    _edit_package(complete, source, edit, "word/document.xml")
    assert read_document(source)[1]["style_name"] == "Normal"
    assert detect_structure(source).chapters

    format_document(source, "general-academic", output, toc_mode="keep")

    assert any(p.style.name == "Heading 1" for p in Document(output).paragraphs)
    assert _normalized_text(Document(output)) == _normalized_text(Document(source))


def test_existing_custom_heading_style_is_reset_to_template_font_and_black(tmp_path):
    source = tmp_path / "themed-heading.docx"
    output = tmp_path / "formatted.docx"
    document = Document()
    parent = document.styles.add_style("Custom Heading Parent", WD_STYLE_TYPE.PARAGRAPH)
    parent.font.name = "Theme Parent Font"
    heading = document.styles["Heading 2"]
    heading.base_style = parent
    heading_rpr = heading._element.get_or_add_rPr()
    heading_fonts = heading_rpr.rFonts
    if heading_fonts is None:
        heading_fonts = OxmlElement("w:rFonts")
        heading_rpr.insert(0, heading_fonts)
    heading_fonts.set(qn("w:asciiTheme"), "majorHAnsi")
    heading_fonts.set(qn("w:hAnsiTheme"), "majorHAnsi")
    color = heading_rpr.find(qn("w:color"))
    if color is None:
        color = OxmlElement("w:color")
        heading_rpr.append(color)
    color.set(qn("w:themeColor"), "accent1")
    document.add_paragraph("CHAPTER ONE: INTRODUCTION", style="Heading 1")
    document.add_paragraph("1.1 Background of the Study", style="Heading 2")
    document.save(source)

    format_document(source, "general-academic", output, toc_mode="keep")

    formatted = Document(output)
    style = formatted.styles["Heading 2"]
    template = load_template("general-academic")
    assert style.base_style.name == "Normal"
    assert style.font.name == template.headings.level_2.font_name
    assert style._element.rPr.rFonts.get(qn("w:ascii")) == template.headings.level_2.font_name
    assert style._element.rPr.rFonts.get(qn("w:asciiTheme")) is None
    color = style._element.rPr.find(qn("w:color"))
    assert color.get(qn("w:val")) == "000000"
    assert color.get(qn("w:themeColor")) is None


def test_latent_heading_styles_without_definitions_are_created(tmp_path):
    complete = tmp_path / "complete.docx"
    sparse = tmp_path / "latent-only.docx"
    output = tmp_path / "formatted.docx"
    _sample_document(complete)

    def edit(root) -> None:
        _remove_style_definitions(*HEADING_STYLES, "Caption")(root)
        latent = root.find(qn("w:latentStyles"))
        if latent is None:
            latent = etree.SubElement(root, qn("w:latentStyles"))
        latent.append(etree.Element(qn("w:lsdException"), {
            qn("w:name"): "Heading 2",
            qn("w:uiPriority"): "10",
        }))

    _edit_package(complete, sparse, edit)
    with ZipFile(sparse) as archive:
        styles_root = etree.fromstring(archive.read("word/styles.xml"))
    assert not any(style.get(qn("w:styleId")) == "Heading2"
                   for style in styles_root.findall(qn("w:style")))
    assert any(item.get(qn("w:name")) == "Heading 2"
               for item in styles_root.findall(f".//{qn('w:lsdException')}"))

    format_document(sparse, "general-academic", output, toc_mode="keep")

    assert Document(output).styles["Heading 2"].style_id == "Heading2"


def test_removed_styles_document_succeeds_through_api(tmp_path, monkeypatch):
    from fastapi.testclient import TestClient

    from app import main
    from app.config import settings

    complete = tmp_path / "complete.docx"
    sparse = tmp_path / "api-missing-styles.docx"
    _sample_document(complete)
    _strip_styles(complete, sparse, *HEADING_STYLES, "Caption")
    monkeypatch.setattr(settings, "storage_dir", tmp_path / "api-storage")
    monkeypatch.setattr(settings, "soffice_path", None)
    monkeypatch.setattr(settings, "max_concurrent_jobs", 1)
    monkeypatch.setenv("SOFFICE_PATH", "")

    with TestClient(main.app) as client:
        response = client.post(
            "/api/jobs",
            files={"file": (sparse.name, sparse.read_bytes(),
                            "application/vnd.openxmlformats-officedocument.wordprocessingml.document")},
            data={"outputs": "docx", "toc_mode": "keep"},
        )

    assert response.status_code == 201, response.text


@pytest.mark.skipif(not REAL_DOCUMENT.is_file(), reason="real-world DOCX is not present")
def test_real_world_document_formats_without_changing_paragraph_text(tmp_path):
    source = Document(REAL_DOCUMENT)
    original_text = _normalized_text(source)
    structure = detect_structure(REAL_DOCUMENT)
    output = tmp_path / "real-world-formatted.docx"

    result = format_document(REAL_DOCUMENT, "general-academic", output, toc_mode="keep")

    assert result.output_path.is_file()
    assert _heading_counts(result.structure) == _heading_counts(structure)
    assert _normalized_text(Document(output)) == original_text
