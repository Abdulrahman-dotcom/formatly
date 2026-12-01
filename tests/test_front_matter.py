from __future__ import annotations

import json

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
import pytest
from pydantic import ValidationError

from app.analysis.structure import DocumentStructure, Heading
from app.formatting.front_matter import FrontMatterDetails, build_front_matter
from app.template_loader import PROJECT_ROOT, TemplateLoadError, load_template


def test_front_matter_template_data_is_loaded():
    template = load_template("general-academic")
    assert template.front_matter.cover.page_break_after is True
    assert template.front_matter.title_page.page_break_before is True
    assert template.front_matter.cover.lines[0].text == "{title}"
    assert template.front_matter.title_page.lines[4].requires == ["department", "institution"]


@pytest.mark.parametrize(("mutate", "field"), [
    (lambda data: data["front_matter"]["cover"]["lines"][0].update({"font_size_pt": -1}), "font_size_pt"),
    (lambda data: data["front_matter"]["cover"]["lines"][0].update({"alignment": "centre"}), "alignment"),
    (lambda data: data["front_matter"]["cover"]["lines"][0].update({"requires": ["unknown"]}), "requires"),
])
def test_invalid_front_matter_template_has_friendly_error(tmp_path, mutate, field):
    source = PROJECT_ROOT / "templates" / "general-academic.json"
    data = json.loads(source.read_text(encoding="utf-8"))
    mutate(data)
    (tmp_path / "general-academic.json").write_text(json.dumps(data), encoding="utf-8")
    with pytest.raises(TemplateLoadError, match=field):
        load_template("general-academic", templates_dir=tmp_path)


def test_details_are_trimmed_and_validate_length_and_controls():
    details = FrontMatterDetails(title="  A   project  ", author=" Student ", month_year="")
    assert details.title == "A project"
    assert details.author == "Student"
    assert details.month_year is None
    with pytest.raises(ValidationError):
        FrontMatterDetails(title="x" * 301)
    with pytest.raises(ValidationError):
        FrontMatterDetails(author="bad\nvalue")


def _structure(title="Original title", lines=None):
    return DocumentStructure(title=title, cover_page_lines=lines or ["Old cover line"],
                             cover_lines=len(lines or ["Old cover line"]),
                             chapters=[Heading("CHAPTER ONE", 1, 2, 1.0)])


def _texts(document):
    return [Paragraph(child, document).text for child in document.element.body.iterchildren()
            if child.tag == qn("w:p")]


def test_generate_replaces_only_detected_cover_and_rebuilds_idempotently():
    document = Document()
    document.add_paragraph("Original title")
    document.add_paragraph("Old cover line")
    document.add_paragraph("CHAPTER ONE: INTRODUCTION")
    document.add_paragraph("Body text remains here.")
    template = load_template("general-academic")
    details = FrontMatterDetails(title="{author}", author="Sample Student", department="Computing",
                                 institution="Example University", degree="BSc", month_year="Nov 2026")

    first = build_front_matter(document, template, details, _structure())
    texts = _texts(document)
    assert first.generated is True
    assert first.replaced_cover_lines == ["Original title", "Old cover line"]
    assert texts[0] == "{author}"
    assert "Sample Student" not in texts[0]
    assert "CHAPTER ONE: INTRODUCTION" in texts
    assert "Body text remains here." in texts
    assert any(p.style.name == "Formatly Cover" for p in document.paragraphs)
    assert any(p.style.name == "Formatly Title Page" for p in document.paragraphs)
    assert any(p.paragraph_format.page_break_before for p in document.paragraphs
               if p.style.name == "Formatly Title Page")

    before = list(texts)
    second = build_front_matter(document, template, details, _structure())
    assert _texts(document) == before
    assert second.replaced_cover_lines == []


def test_unsafe_cover_is_kept_and_no_generated_paragraphs_are_inserted():
    document = Document()
    title = document.add_paragraph("Original title")
    bookmark = OxmlElement("w:bookmarkStart")
    bookmark.set(qn("w:id"), "0")
    bookmark.set(qn("w:name"), "keepme")
    title._p.insert(1, bookmark)
    document.add_paragraph("Old cover line")
    document.add_paragraph("CHAPTER ONE: INTRODUCTION")
    before = _texts(document)

    result = build_front_matter(document, load_template("general-academic"),
                                FrontMatterDetails(title="Replacement"), _structure())
    assert _texts(document) == before
    assert result.generated is False
    assert result.replaced_cover_lines == []
    assert any("could not be replaced safely" in warning for warning in result.warnings)


def test_missing_title_generates_nothing():
    document = Document()
    document.add_paragraph("CHAPTER ONE: INTRODUCTION")
    result = build_front_matter(document, load_template("general-academic"),
                                FrontMatterDetails(), DocumentStructure())
    assert result.generated is False
    assert _texts(document) == ["CHAPTER ONE: INTRODUCTION"]
    assert any("no title" in warning for warning in result.warnings)
