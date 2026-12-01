"""Opt-in generation of cover and title pages from validated user details."""
from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field

from pydantic import BaseModel, ConfigDict, Field, field_validator
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt


_DETAIL_FIELDS = ("title", "author", "matric_number", "department", "faculty",
                  "institution", "degree", "supervisor", "month_year")
_ALIGNMENTS = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
               "right": WD_ALIGN_PARAGRAPH.RIGHT, "justify": WD_ALIGN_PARAGRAPH.JUSTIFY}
_PLACEHOLDER = re.compile(r"\{([a-z_]+)\}")


class FrontMatterDetails(BaseModel):
    model_config = ConfigDict(extra="forbid")
    title: str | None = Field(default=None, max_length=300)
    author: str | None = Field(default=None, max_length=200)
    matric_number: str | None = Field(default=None, max_length=200)
    department: str | None = Field(default=None, max_length=200)
    faculty: str | None = Field(default=None, max_length=200)
    institution: str | None = Field(default=None, max_length=200)
    degree: str | None = Field(default=None, max_length=200)
    supervisor: str | None = Field(default=None, max_length=200)
    month_year: str | None = Field(default=None, max_length=200)

    @field_validator(*_DETAIL_FIELDS, mode="before")
    @classmethod
    def clean_value(cls, value):
        if value is None:
            return None
        if not isinstance(value, str):
            raise ValueError("must be text")
        if any(unicodedata.category(char) == "Cc" for char in value):
            raise ValueError("must not contain control characters")
        value = " ".join(value.split())
        return value or None


@dataclass
class FrontMatterResult:
    counts: dict[str, int] = field(default_factory=lambda: {"cover": 0, "title_page": 0})
    warnings: list[str] = field(default_factory=list)
    replaced_cover_lines: list[str] = field(default_factory=list)
    omitted_lines: list[str] = field(default_factory=list)
    generated: bool = False


def _unsafe_paragraph(paragraph) -> bool:
    unsafe = {"drawing", "pict", "object", "txbxContent", "fldSimple", "fldChar",
              "instrText", "bookmarkStart", "bookmarkEnd", "commentRangeStart",
              "commentRangeEnd", "permStart", "permEnd", "sectPr", "footnoteReference",
              "endnoteReference", "sdt", "altChunk", "customXml"}
    for node in paragraph._p.iter():
        if node is paragraph._p:
            continue
        name = node.tag.rsplit("}", 1)[-1]
        if name in unsafe:
            return True
        if name in {"pPr", "r", "rPr", "t"}:
            continue
        # Paragraph formatting can contain ordinary style properties; run
        # content must remain limited to text and run formatting.
        if any(parent.tag.rsplit("}", 1)[-1] == "pPr" for parent in node.iterancestors()):
            continue
        if any(parent.tag.rsplit("}", 1)[-1] == "rPr" for parent in node.iterancestors()):
            continue
        return True
    return False


def _ensure_styles(document, template) -> None:
    for name, first_line in (("Formatly Cover", template.front_matter.cover.lines[0] if template.front_matter.cover.lines else None),
                             ("Formatly Title Page", template.front_matter.title_page.lines[0] if template.front_matter.title_page.lines else None)):
        styles = document.styles
        style = styles[name] if name in styles else styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = styles["Normal"]
        if first_line is not None:
            style.font.name = template.body.font_name
            style.font.size = Pt(first_line.font_size_pt)
            style.font.bold = first_line.bold
            style.font.italic = first_line.italic
            style.font.all_caps = first_line.all_caps


def _body_paragraphs(document):
    from docx.text.paragraph import Paragraph
    return [Paragraph(child, document) for child in document.element.body.iterchildren()
            if child.tag == qn("w:p")]


def _remove_existing_generated(document) -> None:
    for paragraph in _body_paragraphs(document):
        if paragraph.style and paragraph.style.name in {"Formatly Cover", "Formatly Title Page"}:
            paragraph._p.getparent().remove(paragraph._p)


def _insert_at_start(document, paragraph) -> None:
    body = document.element.body
    body.insert(0, paragraph._p)


def _render_line(line, values: dict[str, str | None]):
    placeholders = _PLACEHOLDER.findall(line.text)
    missing = [name for name in placeholders if not values.get(name)]
    missing.extend(name for name in (line.requires or []) if not values.get(name) and name not in missing)
    if missing:
        return None, missing
    # One substitution pass preserves braces supplied in user text literally.
    return _PLACEHOLDER.sub(lambda match: values.get(match.group(1)) or "", line.text), []


def _build_page(document, settings, style_name: str, values, *, page_break_before: bool):
    from docx.text.paragraph import Paragraph
    result = []
    for index, line in enumerate(settings.lines):
        text, missing = _render_line(line, values)
        if text is None:
            result.append((None, line.id, missing))
            continue
        element = OxmlElement("w:p")
        paragraph = Paragraph(element, document._body)
        paragraph.style = style_name
        paragraph.alignment = _ALIGNMENTS[line.alignment]
        paragraph.paragraph_format.space_before = Pt(line.space_before_pt)
        paragraph.paragraph_format.space_after = Pt(line.space_after_pt)
        if index == 0 and page_break_before:
            paragraph.paragraph_format.page_break_before = True
        run = paragraph.add_run(text)
        # The two named paragraph styles identify generated pages; these per-line
        # settings carry template values that differ between lines.
        run.bold = line.bold
        run.italic = line.italic
        run.font.all_caps = line.all_caps
        if index == 0 or line.font_size_pt != settings.lines[0].font_size_pt:
            run.font.size = Pt(line.font_size_pt)
        result.append((paragraph, line.id, []))
    return result


def build_front_matter(document, template, details: FrontMatterDetails | None,
                       structure) -> FrontMatterResult:
    """Replace safe detected cover paragraphs and prepend generated pages."""
    result = FrontMatterResult()
    _ensure_styles(document, template)
    had_generated_pages = any(
        paragraph.style and paragraph.style.name in {"Formatly Cover", "Formatly Title Page"}
        for paragraph in _body_paragraphs(document)
    )
    _remove_existing_generated(document)
    values = (details or FrontMatterDetails()).model_dump()
    if not values.get("title"):
        values["title"] = structure.title
    if not values.get("title"):
        result.warnings.append("A cover was not generated because no title was supplied or detected.")
        return result

    paragraphs = _body_paragraphs(document)
    selected = []
    if not had_generated_pages:
        for line in structure.cover_page_lines:
            match = next((p for p in paragraphs
                          if line.strip() in [part.strip() for part in p.text.splitlines()]
                          and p not in selected), None)
            if match is not None:
                selected.append(match)
        title = next((p for p in paragraphs if p.text.strip() == (structure.title or "").strip()), None)
        if title is not None and title not in selected:
            selected.append(title)
    body_order = {child: index for index, child in enumerate(document.element.body.iterchildren())}
    selected.sort(key=lambda paragraph: body_order.get(paragraph._p, 10**9))

    # A table before the first front-matter or chapter anchor makes the cover
    # unsafe to replace even though the detector reports paragraph lines only.
    first_anchor = min([item.position for item in structure.front_matter] +
                       [item.position for item in structure.chapters], default=None)
    top_level = list(document.element.body.iterchildren())
    table_before_anchor = False
    for position, child in enumerate(top_level):
        if first_anchor is not None and position >= first_anchor:
            break
        if child.tag == qn("w:tbl"):
            table_before_anchor = True
            break
    if not had_generated_pages and (table_before_anchor or any(_unsafe_paragraph(p) for p in selected)):
        result.warnings.append("The cover could not be replaced safely because a detected cover paragraph contains protected Word content or a table was found in the cover area; the original cover was kept.")
        return result

    result.replaced_cover_lines = [p.text for p in selected]
    for paragraph in selected:
        parent = paragraph._p.getparent()
        if parent is not None:
            parent.remove(paragraph._p)
    if result.replaced_cover_lines:
        result.warnings.append("Replaced cover text: " + " | ".join(result.replaced_cover_lines))

    cover = _build_page(document, template.front_matter.cover, "Formatly Cover", values,
                        page_break_before=False)
    title_page = _build_page(document, template.front_matter.title_page, "Formatly Title Page", values,
                             page_break_before=(template.front_matter.cover.page_break_after
                                                or template.front_matter.title_page.page_break_before))
    generated = [(p, "cover", line_id, missing) for p, line_id, missing in cover]
    generated += [(p, "title_page", line_id, missing) for p, line_id, missing in title_page]
    for paragraph, page, line_id, missing in reversed(generated):
        if paragraph is not None:
            _insert_at_start(document, paragraph)
            result.counts[page] += 1
        else:
            result.omitted_lines.append(line_id)
            result.warnings.append(f"Omitted {page} line '{line_id}' because required details are missing: {', '.join(missing)}.")
    result.generated = result.counts["cover"] > 0
    return result
