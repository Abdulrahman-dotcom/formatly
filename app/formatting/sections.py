"""Section breaks and Word page numbering for formatted documents."""
from __future__ import annotations

from copy import deepcopy
from dataclasses import dataclass

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph

from app.analysis.structure import DocumentStructure
from app.formatting.styles import configure_page, set_run_font_name
from app.template_loader import Template


_NUMBER_FORMATS = {
    "lower-roman": "lowerRoman",
    "upper-roman": "upperRoman",
    "decimal": "decimal",
    "lower-letter": "lowerLetter",
    "upper-letter": "upperLetter",
}
_ALIGNMENT = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
}
_RANGE_ANCHORS = {
    qn("w:bookmarkStart"), qn("w:bookmarkEnd"),
    qn("w:commentRangeStart"), qn("w:commentRangeEnd"),
    qn("w:permStart"), qn("w:permEnd"),
}


@dataclass
class SectionPlan:
    label: str
    start_position: int | None
    end_position: int | None
    number_format: str
    number_start: int
    show_number: bool
    hide_first_number: bool = False


@dataclass
class SectionApplication:
    sections_created: int
    section_numbering: list[bool]


def _has_content_before(document, target) -> bool:
    found_content = False
    for child in document.element.body.iterchildren():
        if child is target._p:
            return found_content
        if child.tag == qn("w:p"):
            paragraph = Paragraph(child, document)
            if paragraph.text.strip() or child.xpath(".//w:drawing | .//w:object | .//w:pict"):
                found_content = True
        elif child.tag == qn("w:tbl"):
            found_content = True
    return found_content


def _main_body_heading(structure: DocumentStructure):
    if structure.chapters:
        return min(structure.chapters, key=lambda heading: heading.position)
    front_positions = {item.position for item in structure.front_matter}
    back_positions = {item.position for item in structure.back_matter}
    candidates = [heading for heading in structure.headings
                  if heading.level == 1
                  and heading.position not in front_positions
                  and heading.position not in back_positions]
    return min(candidates, key=lambda heading: heading.position) if candidates else None


def _build_plan(document, structure: DocumentStructure, template: Template,
                paragraph_refs: dict[int, Paragraph], warnings: list[str]) -> list[SectionPlan]:
    main_heading = _main_body_heading(structure)
    front_heading = min(structure.front_matter, key=lambda item: item.position) if structure.front_matter else None
    if main_heading is None:
        warnings.append("No main body heading was detected; the document was kept in one section.")
        return [SectionPlan(
            "document", None, None, template.main_body.page_number_format,
            template.main_body.start_at, True,
            bool(structure.cover_lines and not template.front_matter.show_number_on_cover),
        )]

    main_paragraph = paragraph_refs.get(main_heading.position)
    if main_paragraph is None or main_paragraph._p.getparent() is not document.element.body:
        warnings.append("The detected main body heading could not be located; the document was kept in one section.")
        return [SectionPlan("document", None, None,
                            template.main_body.page_number_format,
                            template.main_body.start_at, True,
                            bool(structure.cover_lines and not template.front_matter.show_number_on_cover))]

    main_position = main_heading.position
    front_paragraph = paragraph_refs.get(front_heading.position) if front_heading else None
    front_is_before_main = bool(front_heading and front_heading.position < main_position
                                and front_paragraph is not None
                                and front_paragraph._p.getparent() is document.element.body)
    plans: list[SectionPlan] = []

    if front_is_before_main:
        has_cover = _has_content_before(document, front_paragraph)
        if has_cover:
            plans.append(SectionPlan(
                "cover", None, front_heading.position,
                template.front_matter.page_number_format, 1,
                template.front_matter.show_number_on_cover,
            ))
        else:
            warnings.append("No cover content was found before front matter; no separate cover section was created.")
        plans.append(SectionPlan(
            "front matter", front_heading.position, main_position,
            template.front_matter.page_number_format, 1, True,
        ))
        plans.append(SectionPlan(
            "main body", main_position, None,
            template.main_body.page_number_format, template.main_body.start_at, True,
        ))
        return plans

    if front_heading and front_heading.position >= main_position:
        warnings.append("A front matter heading follows the main body start; it remains in the main body section.")
    elif front_heading is None:
        warnings.append("No front matter heading was detected; only cover and main body sections were considered.")
    has_cover = _has_content_before(document, main_paragraph)
    if has_cover:
        plans.append(SectionPlan(
            "cover", None, main_position,
            template.front_matter.page_number_format, 1,
            template.front_matter.show_number_on_cover,
        ))
    plans.append(SectionPlan(
        "main body", main_position, None,
        template.main_body.page_number_format, template.main_body.start_at, True,
    ))
    return plans


def _old_section_properties(document):
    body = document.element.body
    found = []
    for position, child in enumerate(body.iterchildren()):
        if child.tag != qn("w:p"):
            continue
        ppr = child.find(qn("w:pPr"))
        if ppr is not None:
            sectpr = ppr.find(qn("w:sectPr"))
            if sectpr is not None:
                found.append((position, deepcopy(sectpr)))
    final = body.find(qn("w:sectPr"))
    if final is None:
        final = OxmlElement("w:sectPr")
    return found, deepcopy(final)


def _properties_for_plan(plan: SectionPlan, old_breaks, old_final):
    start = plan.start_position if plan.start_position is not None else -1
    candidates = [(position, props) for position, props in old_breaks if position >= start]
    return deepcopy(min(candidates, key=lambda pair: pair[0])[1] if candidates else old_final)


def _remove_old_paragraph_section_properties(document) -> None:
    for child in document.element.body.iterchildren():
        if child.tag != qn("w:p"):
            continue
        ppr = child.find(qn("w:pPr"))
        if ppr is not None:
            sectpr = ppr.find(qn("w:sectPr"))
            if sectpr is not None:
                ppr.remove(sectpr)


def _set_child(parent, tag: str, attributes: dict[str, str], *, before: tuple[str, ...] = ()):
    element = parent.find(qn(tag))
    if element is None:
        element = OxmlElement(tag)
        if before:
            element = parent.insert_element_before(element, *before)
        else:
            parent.append(element)
    for name, value in attributes.items():
        element.set(qn(name), value)
    return element


def _configure_section_properties(sectpr, plan: SectionPlan, *, is_boundary: bool) -> None:
    for child in list(sectpr.findall(qn("w:footerReference"))):
        sectpr.remove(child)
    section_type = sectpr.find(qn("w:type"))
    if is_boundary:
        _set_child(sectpr, "w:type", {"w:val": "nextPage"},
                   before=("w:pgSz", "w:pgMar", "w:paperSrc", "w:pgBorders", "w:lnNumType",
                           "w:pgNumType", "w:cols", "w:formProt", "w:vAlign", "w:noEndnote",
                           "w:titlePg", "w:textDirection", "w:bidi", "w:rtlGutter", "w:docGrid",
                           "w:printerSettings", "w:sectPrChange"))
    elif section_type is not None:
        sectpr.remove(section_type)
    _set_child(sectpr, "w:pgNumType", {
        "w:fmt": _NUMBER_FORMATS[plan.number_format],
        "w:start": str(plan.number_start),
    }, before=("w:cols", "w:formProt", "w:vAlign", "w:noEndnote", "w:titlePg",
               "w:textDirection", "w:bidi", "w:rtlGutter", "w:docGrid",
               "w:printerSettings", "w:sectPrChange"))
    title_page = _set_child(sectpr, "w:titlePg", {"w:val": "0"},
                            before=("w:textDirection", "w:bidi", "w:rtlGutter", "w:docGrid",
                                    "w:printerSettings", "w:sectPrChange"))
    title_page.set(qn("w:val"), "0")


def _paragraph_has_footer_text(footer) -> bool:
    return any((node.text or "").strip()
               for node in footer._element.xpath(".//w:t | .//w:instrText"))


def _request_field_update(document) -> None:
    update_fields = document.settings._element.find(qn("w:updateFields"))
    if update_fields is None:
        update_fields = OxmlElement("w:updateFields")
        document.settings._element.append(update_fields)
    update_fields.set(qn("w:val"), "true")


def _make_run(paragraph, template: Template, text: str | None = None):
    run = paragraph.add_run(text or "")
    set_run_font_name(run, template.body.font_name)
    run.font.size = Pt(template.body.font_size_pt)
    return run


def _add_field_run(paragraph, template: Template, *, field_char: str | None = None,
                   instruction: str | None = None, text: str | None = None) -> None:
    run = _make_run(paragraph, template, text)
    if field_char is not None:
        element = OxmlElement("w:fldChar")
        element.set(qn("w:fldCharType"), field_char)
        run._r.append(element)
    elif instruction is not None:
        element = OxmlElement("w:instrText")
        element.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        element.text = instruction
        run._r.append(element)


def _add_page_field(paragraph, template: Template, *, hide_page_one: bool = False) -> None:
    if hide_page_one:
        _add_field_run(paragraph, template, field_char="begin")
        _add_field_run(paragraph, template, instruction=" IF ")
        _add_field_run(paragraph, template, field_char="begin")
        _add_field_run(paragraph, template, instruction=" PAGE ")
        _add_field_run(paragraph, template, field_char="separate")
        _add_field_run(paragraph, template, text="1")
        _add_field_run(paragraph, template, field_char="end")
        _add_field_run(paragraph, template, instruction=' = 1 "" ')
        _add_field_run(paragraph, template, field_char="begin")
        _add_field_run(paragraph, template, instruction=" PAGE ")
        _add_field_run(paragraph, template, field_char="separate")
        _add_field_run(paragraph, template, text="1")
        _add_field_run(paragraph, template, field_char="end")
        _add_field_run(paragraph, template, field_char="separate")
        _add_field_run(paragraph, template, text="")
        _add_field_run(paragraph, template, field_char="end")
        return
    _add_field_run(paragraph, template, field_char="begin")
    _add_field_run(paragraph, template, instruction=" PAGE ")
    _add_field_run(paragraph, template, field_char="separate")
    _add_field_run(paragraph, template, text="1")
    _add_field_run(paragraph, template, field_char="end")


def _copy_header_content_and_add_field(section, template: Template, alignment,
                                       saved_content, source_part) -> None:
    header = section.header
    for reference in list(section._sectPr.findall(qn("w:headerReference"))):
        section._sectPr.remove(reference)
    header = section.header
    header.is_linked_to_previous = False
    header_element = header._element
    for child in list(header_element):
        header_element.remove(child)
    for child in saved_content:
        copied = deepcopy(child)
        for node in copied.iter():
            for attribute in (qn("r:id"), qn("r:embed"), qn("r:link")):
                relationship_id = node.get(attribute)
                if relationship_id is None:
                    continue
                relationship = source_part.rels[relationship_id]
                if relationship.is_external:
                    new_id = header.part.relate_to(
                        relationship.target_ref, relationship.reltype, is_external=True,
                    )
                else:
                    new_id = header.part.relate_to(relationship.target_part, relationship.reltype)
                node.set(attribute, new_id)
        header_element.append(copied)
    if not any((node.text or "").strip()
               for node in header_element.xpath(".//w:t | .//w:instrText")):
        for child in list(header_element):
            header_element.remove(child)
    paragraph = header.add_paragraph()
    paragraph.alignment = alignment
    _add_page_field(paragraph, template)


def _clear_footer(section, template: Template, *, show_number: bool,
                  alignment, hide_page_one: bool = False) -> None:
    footer = section.footer
    footer.is_linked_to_previous = False
    footer_element = footer._element
    for child in list(footer_element):
        footer_element.remove(child)
    paragraph = footer.add_paragraph()
    paragraph.alignment = alignment
    if show_number:
        _add_page_field(paragraph, template, hide_page_one=hide_page_one)


def _remove_boundary_page_break(paragraph: Paragraph) -> None:
    breaks = list(paragraph._p.xpath(".//w:br"))
    nodes = list(paragraph._p.iter())
    for break_element in breaks:
        kind = break_element.get(qn("w:type"))
        if kind != "page" and not (kind is None and not paragraph.text.strip()):
            continue
        after = nodes[nodes.index(break_element) + 1:]
        if any((node.tag == qn("w:t") and (node.text or "").strip())
               or (node.tag == qn("w:br") and node.get(qn("w:type")) not in {"page", None})
               or (node.tag not in {qn("w:r"), qn("w:rPr"), qn("w:pPr"), qn("w:t"),
                                   qn("w:br"), qn("w:lastRenderedPageBreak")} | _RANGE_ANCHORS
                   and node is not break_element
                   and not any(parent.tag in {qn("w:pPr"), qn("w:rPr")} for parent in node.iterancestors()))
               for node in after):
            continue
        parent = break_element.getparent()
        if parent is not None:
            parent.remove(break_element)


def _insert_section_break(document, target: Paragraph, sectpr) -> None:
    body = document.element.body
    children = list(body.iterchildren())
    target_index = children.index(target._p)
    previous = children[target_index - 1] if target_index else None
    if previous is not None and previous.tag == qn("w:p"):
        carrier = previous
    else:
        # A table or another non-paragraph block cannot carry the body section
        # properties, so add the minimal paragraph at the boundary.
        carrier = OxmlElement("w:p")
        body.insert(target_index, carrier)
    paragraph = Paragraph(carrier, document)
    _remove_boundary_page_break(paragraph)
    ppr = carrier.get_or_add_pPr()
    previous_sectpr = ppr.find(qn("w:sectPr"))
    if previous_sectpr is not None:
        ppr.remove(previous_sectpr)
    ppr.append(sectpr)
    # The nextPage section break is sufficient to start the section. Prevent
    # the first Heading 1 from requesting another page break.
    target.paragraph_format.page_break_before = False


def apply_document_sections(document, structure: DocumentStructure, template: Template,
                            paragraph_refs: dict[int, Paragraph], warnings: list[str]) -> SectionApplication:
    """Replace existing section breaks/footers with the detector-driven plan."""
    plans = _build_plan(document, structure, template, paragraph_refs, warnings)
    original_breaks, original_final = _old_section_properties(document)
    original_footer_text = any(_paragraph_has_footer_text(section.footer)
                               for section in document.sections)
    if original_footer_text:
        warnings.append("Existing footer text was replaced with template page numbering.")

    body = document.element.body
    _remove_old_paragraph_section_properties(document)

    targets: dict[int, Paragraph] = {}
    for position, paragraph in paragraph_refs.items():
        if paragraph._p.getparent() is body:
            targets[position] = paragraph

    section_properties = []
    for index, plan in enumerate(plans):
        properties = _properties_for_plan(plan, original_breaks, original_final)
        _configure_section_properties(properties, plan, is_boundary=index < len(plans) - 1)
        section_properties.append(properties)

    # Attach each non-final section's properties to the paragraph immediately
    # before its next section begins. The final properties remain body-level.
    for index, plan in enumerate(plans[:-1]):
        boundary_position = plans[index + 1].start_position
        target = targets.get(boundary_position) if boundary_position is not None else None
        if target is None:
            warnings.append(f"Could not locate the {plans[index + 1].label} boundary; a section break was skipped.")
            continue
        _insert_section_break(document, target, section_properties[index])

    first_start = plans[0].start_position
    first_paragraph = targets.get(first_start) if first_start is not None else None
    if first_paragraph is not None and not _has_content_before(document, first_paragraph):
        first_paragraph.paragraph_format.page_break_before = False

    old_final = body.find(qn("w:sectPr"))
    if old_final is not None:
        body.remove(old_final)
    body.append(section_properties[-1])

    configure_page(document, template)
    sections = list(document.sections)
    number_position = template.main_body.number_position
    alignment_name = number_position.split("-", 1)[1]
    alignment = _ALIGNMENT[alignment_name]
    top_position = number_position.startswith("top-")

    header_sources = []
    if top_position:
        for section in sections:
            header = section.header
            header_sources.append(([deepcopy(child) for child in header._element], header.part))

    for index, (section, plan) in enumerate(zip(sections, plans)):
        section.different_first_page_header_footer = False
        if top_position and plan.show_number:
            saved_content, source_part = header_sources[index]
            _copy_header_content_and_add_field(section, template, alignment,
                                               saved_content, source_part)
            _clear_footer(section, template, show_number=False, alignment=alignment)
        else:
            _clear_footer(section, template, show_number=plan.show_number,
                          alignment=alignment,
                          hide_page_one=plan.hide_first_number and structure.cover_lines > 0)

    if any(plan.hide_first_number and structure.cover_lines > 0 for plan in plans):
        _request_field_update(document)

    return SectionApplication(len(sections), [plan.show_number for plan in plans])
