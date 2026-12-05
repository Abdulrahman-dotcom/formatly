"""Word TOC/list fields, safe typed-list replacement, and PDF page mapping."""
from __future__ import annotations

import re
import shutil
import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from docx.text.paragraph import Paragraph

from app.analysis.heading_detector import is_typed_page_entry
from app.analysis.structure import DocumentStructure, Heading, Section
from app.export.pdf_export import PdfExportResult
from app.formatting.styles import ensure_style, safe_paragraph_style


_PAGE_KIND = {
    "table of contents": "table_of_contents",
    "contents": "table_of_contents",
    "list of figures": "list_of_figures",
    "list of tables": "list_of_tables",
}
_ROMAN = ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"),
          (90, "xc"), (50, "l"), (40, "xl"), (10, "x"), (9, "ix"),
          (5, "v"), (4, "iv"), (1, "i"))
_UNSAFE = {"drawing", "pict", "object", "txbxContent", "fldSimple", "fldChar",
           "instrText", "bookmarkStart", "bookmarkEnd", "commentRangeStart",
           "commentRangeEnd", "permStart", "permEnd", "sectPr", "footnoteReference",
           "endnoteReference", "sdt", "altChunk", "customXml", "hyperlink"}


@dataclass
class TocEntry:
    text: str
    level: int
    paragraph: Paragraph
    position: int
    kind: str = "heading"
    bookmark: str = ""
    page_number: str = "00"


@dataclass
class ContentsBuildResult:
    toc_generated: bool = False
    toc_entries: int = 0
    lists_generated: list[str] = field(default_factory=list)
    replaced_toc_lines: list[str] = field(default_factory=list)
    entries: list[TocEntry] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    page_titles: list[str] = field(default_factory=list)
    main_body_text: str | None = None
    first_front_text: str | None = None
    first_generated_heading: Paragraph | None = None
    field_pages: list["FieldPage"] = field(default_factory=list)


@dataclass
class FieldPage:
    kind: str
    heading: Paragraph
    entries: list[TocEntry]
    instruction: str
    font_size: float


@dataclass
class PageNumberResult:
    page_numbers: dict[str, str]
    missing: list[str]


def normalize_text(text: str) -> str:
    return " ".join((text or "").replace("\u00ad", "").split()).casefold()


def roman_number(value: int) -> str:
    if value <= 0:
        return str(value)
    result = []
    for amount, numeral in _ROMAN:
        count, value = divmod(value, amount)
        result.append(numeral * count)
    return "".join(result)


def _local(node) -> str:
    return node.tag.rsplit("}", 1)[-1]


def _plain_paragraph(paragraph: Paragraph) -> bool:
    for node in paragraph._p.iter():
        if node is paragraph._p:
            continue
        name = _local(node)
        if name in _UNSAFE:
            return False
        if name in {"pPr", "r", "rPr", "t", "tab"}:
            continue
        if any(_local(parent) == "pPr" for parent in node.iterancestors()):
            continue
        if any(_local(parent) == "rPr" for parent in node.iterancestors()):
            continue
        return False
    return True


def _page_break(paragraph: Paragraph) -> bool:
    return bool(paragraph.paragraph_format.page_break_before or
                paragraph._p.xpath(".//w:br[@w:type='page']"))


def _typed_list_body(document, heading: Paragraph, next_front_paragraphs: set) -> list[Paragraph] | None:
    body = document.element.body
    children = list(body.iterchildren())
    start = children.index(heading._p) + 1
    result = []
    for child in children[start:]:
        if child in next_front_paragraphs:
            break
        if child.tag == qn("w:tbl"):
            return None
        if child.tag != qn("w:p"):
            continue
        paragraph = Paragraph(child, document)
        if _page_break(paragraph):
            break
        text = paragraph.text.strip()
        if not text:
            if not _plain_paragraph(paragraph):
                return None
            continue
        if not is_typed_page_entry(text):
            break
        if not _plain_paragraph(paragraph):
            return None
        result.append(paragraph)
    return result


def _target_front_section(section: Section) -> str | None:
    return _PAGE_KIND.get(normalize_text(section.title).rstrip(":")) or _PAGE_KIND.get(section.kind.casefold())


def _make_paragraph(document, style: str, text: str = "") -> Paragraph:
    element = OxmlElement("w:p")
    paragraph = Paragraph(element, document._body)
    paragraph.style = ensure_style(document, style)
    if text:
        paragraph.add_run(text)
    return paragraph


def _insert(document, index: int, paragraph: Paragraph) -> None:
    document.element.body.insert(index, paragraph._p)


def _existing_bookmark_ids(document) -> list[int]:
    result = []
    for node in document.element.body.xpath(".//w:bookmarkStart"):
        try:
            result.append(int(node.get(qn("w:id"), "0")))
        except ValueError:
            continue
    return result


def _remove_generated_bookmarks(document) -> None:
    for node in list(document.element.body.xpath(".//w:bookmarkStart")):
        if (node.get(qn("w:name")) or "").startswith("_TocFormatly"):
            bookmark_id = node.get(qn("w:id"))
            parent = node.getparent()
            if parent is not None:
                parent.remove(node)
            for end in list(document.element.body.xpath(".//w:bookmarkEnd")):
                if end.get(qn("w:id")) == bookmark_id and end.getparent() is not None:
                    end.getparent().remove(end)


def _attach_bookmarks(document, entries: list[TocEntry]) -> None:
    existing_names = {node.get(qn("w:name")) for node in document.element.body.xpath(".//w:bookmarkStart")}
    next_id = max(_existing_bookmark_ids(document), default=-1) + 1
    existing_numbers = [int(match.group(1)) for name in existing_names
                        if (match := re.fullmatch(r"_TocFormatly(\d+)", name or ""))]
    counter = max(existing_numbers, default=0) + 1
    for entry in entries:
        if entry.bookmark:
            continue
        entry.bookmark = f"_TocFormatly{counter}"
        start = OxmlElement("w:bookmarkStart")
        start.set(qn("w:id"), str(next_id))
        start.set(qn("w:name"), entry.bookmark)
        end = OxmlElement("w:bookmarkEnd")
        end.set(qn("w:id"), str(next_id))
        p = entry.paragraph._p
        ppr = p.find(qn("w:pPr"))
        p.insert(1 if ppr is not None else 0, start)
        p.append(end)
        next_id += 1
        counter += 1


def _append_field_char(parent, value: str) -> None:
    run = OxmlElement("w:r")
    field = OxmlElement("w:fldChar")
    field.set(qn("w:fldCharType"), value)
    run.append(field)
    parent.append(run)


def _append_instruction(parent, text: str) -> None:
    run = OxmlElement("w:r")
    instruction = OxmlElement("w:instrText")
    instruction.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instruction.text = text
    run.append(instruction)
    parent.append(run)


def _append_text_run(parent, text: str, font_size: float | None = None) -> None:
    run = OxmlElement("w:r")
    if font_size is not None:
        rpr = OxmlElement("w:rPr")
        size = OxmlElement("w:sz")
        size.set(qn("w:val"), str(round(font_size * 2)))
        rpr.append(size)
        run.append(rpr)
    node = OxmlElement("w:t")
    node.text = text
    run.append(node)
    parent.append(run)


def _append_tab(parent) -> None:
    run = OxmlElement("w:r")
    run.append(OxmlElement("w:tab"))
    parent.append(run)


def _append_pageref(parent, bookmark: str, page_number: str, font_size: float | None = None) -> None:
    _append_field_char(parent, "begin")
    _append_instruction(parent, f" PAGEREF {bookmark} \\h ")
    _append_field_char(parent, "separate")
    _append_text_run(parent, page_number, font_size)
    _append_field_char(parent, "end")


def _configure_entry_paragraph(paragraph: Paragraph, entry: TocEntry, template, document,
                               *, font_size: float | None = None) -> None:
    settings = template.table_of_contents
    paragraph.style = ensure_style(document, "Formatly TOC")
    paragraph.paragraph_format.left_indent = Cm(max(0, entry.level - 1) * settings.indent_per_level_cm)
    paragraph.paragraph_format.line_spacing = settings.entry_line_spacing
    paragraph.paragraph_format.space_after = Pt(settings.space_after_pt)
    section = document.sections[0]
    usable = section.page_width - section.left_margin - section.right_margin
    usable -= paragraph.paragraph_format.left_indent or 0
    paragraph.paragraph_format.tab_stops.add_tab_stop(
        usable, WD_TAB_ALIGNMENT.RIGHT,
        WD_TAB_LEADER.DOTS if settings.dot_leader else WD_TAB_LEADER.SPACES,
    )
    if font_size is not None:
        for run in paragraph.runs:
            run.font.size = Pt(font_size)


def build_fields(document, entries: list[TocEntry], *, field_instruction: str,
                 template, font_size: float | None = None,
                 bold_level_1: bool = False) -> list[Paragraph]:
    """Build cached complex TOC fields and internal hyperlinks from entries."""
    _attach_bookmarks(document, entries)
    paragraphs = []
    for entry in entries or [TocEntry("", 1, None, -1)]:
        paragraph = _make_paragraph(document, "Formatly TOC")
        _configure_entry_paragraph(paragraph, entry, template, document, font_size=font_size)
        paragraphs.append(paragraph)

    first = paragraphs[0]._p
    _append_field_char(first, "begin")
    _append_instruction(first, f" {field_instruction} ")
    _append_field_char(first, "separate")
    if entries:
        for paragraph, entry in zip(paragraphs, entries):
            hyperlink = OxmlElement("w:hyperlink")
            hyperlink.set(qn("w:anchor"), entry.bookmark)
            run = OxmlElement("w:r")
            if font_size is not None:
                rpr = OxmlElement("w:rPr")
                size = OxmlElement("w:sz")
                size.set(qn("w:val"), str(round(font_size * 2)))
                rpr.append(size)
                run.append(rpr)
            text = OxmlElement("w:t")
            text.text = entry.text
            run.append(text)
            if bold_level_1 and entry.level == 1:
                rpr = run.find(qn("w:rPr"))
                if rpr is None:
                    rpr = OxmlElement("w:rPr")
                    run.insert(0, rpr)
                rpr.append(OxmlElement("w:b"))
            hyperlink.append(run)
            _append_tab(hyperlink)
            _append_pageref(hyperlink, entry.bookmark, entry.page_number, font_size)
            paragraph._p.append(hyperlink)
    else:
        _append_text_run(first, "–")
    _append_field_char(paragraphs[-1]._p, "end")
    return paragraphs


def _page_contains(page_text: str, search_text: str) -> bool:
    def searchable(value: str) -> str:
        value = (value or "").replace("\u00ad", "").casefold()
        return " ".join(re.sub(r"[^\w]+", " ", value).split())

    needle = searchable(search_text)
    haystack = searchable(page_text)
    return bool(needle and f" {needle} " in f" {haystack} ")


def _find_pages(page_texts: list[str], text: str) -> list[int]:
    return [index for index, page in enumerate(page_texts) if _page_contains(page, text)]


def compute_page_numbers(entries: list[TocEntry], page_texts: list[str], *,
                         main_body_text: str | None,
                         first_front_text: str | None = None,
                         page_titles: list[str] | None = None,
                         main_body_start: int = 1,
                         front_number_format: str = "lower-roman") -> PageNumberResult:
    """Map collected entry text to physical pages, then to printed page labels."""
    titles = page_titles or []
    toc_pages = [page for title in titles for page in _find_pages(page_texts, title)]
    after_contents = max(toc_pages, default=-1) + 1
    body_matches = _find_pages(page_texts, main_body_text or "")
    # The real body occurrence follows the cached TOC occurrence on the page
    # list; choosing the last match prevents entries matching the contents.
    body_page = max(body_matches, default=after_contents)
    missing = []
    if main_body_text and not body_matches:
        missing.append(f"main body start heading: {main_body_text}")
    front_matches = _find_pages(page_texts, first_front_text or "")
    front_page = max((page for page in front_matches if page < body_page), default=after_contents)
    mapping = {}
    cursor = max(after_contents, body_page)
    for entry in entries:
        candidate_pages = _find_pages(page_texts, entry.text)
        is_front = entry.kind == "front"
        threshold = 0 if is_front else cursor
        if is_front:
            found = max((page for page in candidate_pages if page < after_contents), default=None)
        elif entry.kind in {"figure", "table"}:
            found = next((page for page in candidate_pages), None)
        else:
            found = next((page for page in candidate_pages if page >= threshold), None)
        if found is None:
            missing.append(entry.text)
            mapping[entry.bookmark] = "–"
            continue
        if not is_front:
            cursor = found
        if found >= body_page:
            printed = str(main_body_start + found - body_page)
        else:
            value = found - front_page + 1
            printed = roman_number(value)
            if front_number_format == "upper-roman":
                printed = printed.upper()
            elif front_number_format == "decimal":
                printed = str(value)
        mapping[entry.bookmark] = printed
    return PageNumberResult(mapping, missing)


def _front_heading_paragraphs(structure: DocumentStructure, paragraphs: dict[int, Paragraph]) -> set:
    return {paragraphs[section.position]._p for section in structure.front_matter
            if section.position in paragraphs}


def _page_successor(document, template, structure, paragraphs, page_kind: str):
    order = template.front_matter.section_order
    target_order = order.index(page_kind) if page_kind in order else len(order)
    later = [(order.index(section.kind), section.position, paragraphs.get(section.position))
             for section in structure.front_matter
             if section.kind in order and order.index(section.kind) > target_order
             and paragraphs.get(section.position) is not None]
    if later:
        return min(later, key=lambda item: (item[0], item[1]))[2]._p
    main = list(structure.chapters)
    if not main:
        front_positions = {section.position for section in structure.front_matter}
        main = [heading for heading in structure.headings
                if heading.level == 1 and heading.position not in front_positions]
    target = min(main, key=lambda item: item.position) if main else None
    return paragraphs.get(target.position)._p if target and paragraphs.get(target.position) else None


def _insert_page(document, heading: Paragraph | None, anchor, title: str,
                 entries: list[TocEntry], instruction: str, template, *,
                 font_size: float | None = None,
                 bold_level_1: bool = False) -> Paragraph:
    body = document.element.body
    if heading is None:
        title_paragraph = _make_paragraph(document, "Formatly Front Heading", title)
        if anchor is None:
            insert_index = max(0, len(body) - (1 if body.find(qn("w:sectPr")) is not None else 0))
        else:
            insert_index = list(body.iterchildren()).index(anchor)
        _insert(document, insert_index, title_paragraph)
        heading = title_paragraph
    content = build_fields(document, entries, field_instruction=instruction,
                           template=template, font_size=font_size,
                           bold_level_1=bold_level_1)
    body_children = list(body.iterchildren())
    insert_index = body_children.index(heading._p) + 1
    for paragraph in content:
        body.insert(insert_index, paragraph._p)
        insert_index += 1
    return heading


def prepare_contents(document, template, structure: DocumentStructure,
                     paragraphs: dict[int, Paragraph]) -> ContentsBuildResult:
    """Create requested TOC/list pages in the configured front matter order."""
    result = ContentsBuildResult()
    _remove_generated_bookmarks(document)
    section_by_kind = {}
    for section in structure.front_matter:
        page_kind = _target_front_section(section)
        if page_kind:
            section_by_kind.setdefault(page_kind, section)
    targets = {
        "table_of_contents": (template.table_of_contents.title_text,
                              f'TOC \\o "1-{template.table_of_contents.levels_included}" \\h \\z',
                              None),
        "list_of_figures": (template.list_of_figures.title_text,
                            'TOC \\h \\z \\t "Formatly Figure Caption,1"',
                            "figure"),
        "list_of_tables": (template.list_of_tables.title_text,
                           'TOC \\h \\z \\t "Formatly Table Caption,1"',
                           "table"),
    }
    headings = []
    front_positions = {section.position for section in structure.front_matter}
    back_positions = {section.position for section in structure.back_matter}
    for heading in structure.headings:
        if heading.level > template.table_of_contents.levels_included:
            continue
        heading_position = heading.positions[0] if heading.positions else heading.position
        # Front/back section labels are added below from their section records.
        # Keeping their detector heading here as well would duplicate them,
        # especially when include_front_matter is enabled.
        if heading_position in front_positions or heading_position in back_positions:
            continue
        paragraph = paragraphs.get(heading_position)
        if paragraph is not None:
            headings.append(TocEntry(heading.text, heading.level, paragraph,
                                     heading_position))
    if template.table_of_contents.include_front_matter:
        for section in structure.front_matter:
            paragraph = paragraphs.get(section.position)
            if paragraph is not None:
                headings.append(TocEntry(section.title, 1, paragraph, section.position, "front"))
    for section in structure.back_matter:
        paragraph = paragraphs.get(section.position)
        if paragraph is not None:
            headings.append(TocEntry(section.title, 1, paragraph, section.position, "back"))
    headings.sort(key=lambda entry: entry.position)

    caption_entries = {kind: [] for kind in ("figure", "table")}
    for caption in structure.captions:
        kind = caption.facts.get("caption_type")
        paragraph = paragraphs.get(caption.position)
        if kind in caption_entries and paragraph is not None:
            caption_entries[kind].append(TocEntry(caption.text, 1, paragraph,
                                                  caption.position, kind))
    known_caption_positions = {
        entry.position for entries in caption_entries.values() for entry in entries
    }
    for position, paragraph in paragraphs.items():
        style_name = safe_paragraph_style(paragraph).name
        kind = None
        if style_name == "Formatly Figure Caption":
            kind = "figure"
        elif style_name == "Formatly Table Caption":
            kind = "table"
        if kind is not None and position not in known_caption_positions:
            caption_entries[kind].append(TocEntry(
                paragraph.text, 1, paragraph, position, kind,
            ))

    next_front = _front_heading_paragraphs(structure, paragraphs)
    order = template.front_matter.section_order
    page_kinds = ("table_of_contents", "list_of_figures", "list_of_tables")
    page_kinds = tuple(sorted(page_kinds, key=lambda item: order.index(item)
                              if item in order else len(order)))
    for page_kind in page_kinds:
        title, instruction, caption_kind = targets[page_kind]
        section = section_by_kind.get(page_kind)
        heading = paragraphs.get(section.position) if section else None
        if heading is None:
            normalized_title = normalize_text(title).rstrip(":")
            heading = next(
                (paragraph for paragraph in document.paragraphs
                 if normalize_text(paragraph.text).rstrip(":") == normalized_title),
                None,
            )
        if caption_kind and not caption_entries[caption_kind]:
            if heading is not None:
                result.warnings.append(f"A typed {title} page was left unchanged because no {caption_kind} captions were detected.")
            continue
        entries = headings if page_kind == "table_of_contents" else caption_entries[caption_kind]
        removed = []
        if heading is not None:
            body = document.element.body
            child_index = list(body.iterchildren()).index(heading._p)
            following_front = {p for p in next_front if p is not heading._p
                               and list(body.iterchildren()).index(p) > child_index}
            old_body = _typed_list_body(document, heading, following_front)
            if old_body is None:
                result.warnings.append(f"The typed {title} entries were not replaced because their content was not safe to remove.")
                continue
            removed = [item.text for item in old_body]
            for item in old_body:
                if item._p.getparent() is not None:
                    item._p.getparent().remove(item._p)
            result.replaced_toc_lines.extend(removed)
            anchor = None
        else:
            anchor = _page_successor(document, template, structure, paragraphs, page_kind)
        font_size = (template.table_of_contents.entry_font_size_pt
                     if page_kind == "table_of_contents" else
                     template.list_of_figures.entry_font_size_pt
                     if page_kind == "list_of_figures" else
                     template.list_of_tables.entry_font_size_pt)
        if heading is None:
            heading = _insert_page(document, None, anchor, title, entries, instruction,
                                   template, font_size=font_size,
                                   bold_level_1=(page_kind == "table_of_contents"
                                                 and template.table_of_contents.bold_level_1))
        else:
            content = build_fields(document, entries, field_instruction=instruction,
                                   template=template, font_size=font_size,
                                   bold_level_1=(page_kind == "table_of_contents"
                                                 and template.table_of_contents.bold_level_1))
            body = document.element.body
            insert_index = list(body.iterchildren()).index(heading._p) + 1
            for para in content:
                body.insert(insert_index, para._p)
                insert_index += 1
        if result.first_generated_heading is None:
            result.first_generated_heading = heading
        result.page_titles.append(title if section is None else section.title)
        result.field_pages.append(FieldPage(page_kind, heading, entries, instruction, font_size))
        if page_kind == "table_of_contents":
            result.toc_generated = True
            result.toc_entries = len(entries) + sum(
                len(captions) for captions in caption_entries.values()
            )
            result.entries.extend(entries)
        else:
            result.lists_generated.append(page_kind)
            result.entries.extend(entries)
        if removed:
            result.warnings.append("Replaced typed contents lines: " + " | ".join(removed))

    main_heading = min(structure.chapters, key=lambda item: item.position) if structure.chapters else None
    if main_heading is None:
        candidates = [heading for heading in structure.headings
                      if heading.level == 1 and heading.position not in front_positions
                      and heading.position not in back_positions]
        main_heading = min(candidates, key=lambda item: item.position) if candidates else None
    result.main_body_text = main_heading.text if main_heading else None
    first_front = min(structure.front_matter, key=lambda item: item.position) if structure.front_matter else None
    result.first_front_text = first_front.title if first_front else None
    return result


PdfTextProvider = Callable[[str], list[str]]
PdfExporter = Callable[..., PdfExportResult]


class _OptionalStepBudgetExceeded(Exception):
    pass


def default_pdf_text_provider(docx_path: str, *,
                              pdf_exporter: PdfExporter | None = None) -> list[str]:
    from pypdf import PdfReader
    from app.config import settings
    if pdf_exporter is None:
        from app.export.pdf_export import export_pdf
        pdf_exporter = export_pdf

    timeout = min(settings.pdf_export_timeout_seconds, settings.toc_pass_timeout_seconds)
    source = Path(docx_path)
    result = pdf_exporter(source, source.parent, timeout_seconds=timeout)
    reader = PdfReader(str(result.pdf_path))
    return [page.extract_text() or "" for page in reader.pages]


def set_update_fields(document) -> None:
    settings = document.settings._element
    update = settings.find(qn("w:updateFields"))
    if update is None:
        update = OxmlElement("w:updateFields")
        settings.append(update)
    update.set(qn("w:val"), "true")


def remove_generated_entries(document) -> bool:
    """Remove cached field result paragraphs from a prior Formatly pass."""
    removed = False
    for child in list(document.element.body.iterchildren()):
        if child.tag != qn("w:p"):
            continue
        paragraph = Paragraph(child, document)
        if safe_paragraph_style(paragraph).name == "Formatly TOC":
            child.getparent().remove(child)
            removed = True
    return removed


def _rebuild_field_pages(document, pages: list[FieldPage], template) -> None:
    remove_generated_entries(document)
    for page in pages:
        content = build_fields(
            document, page.entries, field_instruction=page.instruction,
            template=template, font_size=page.font_size,
            bold_level_1=(page.kind == "table_of_contents"
                          and template.table_of_contents.bold_level_1),
        )
        body = document.element.body
        index = list(body.iterchildren()).index(page.heading._p) + 1
        for paragraph in content:
            body.insert(index, paragraph._p)
            index += 1


def finalize_page_numbers(document, build: ContentsBuildResult, template, output_docx: Path,
                          *, pdf_text_provider: PdfTextProvider | None = None,
                          pdf_exporter: PdfExporter | None = None,
                          optional_step_allowed: Callable[[], bool] | None = None
                          ) -> tuple[str, Path | None, int | None, list[str]]:
    """Run cached-result PDF passes; return status, reusable final PDF, pages, warnings."""
    from app.config import settings
    from app.export.pdf_export import find_soffice

    warnings = []
    mode = settings.toc_page_numbers
    if mode == "off":
        for entry in build.entries:
            entry.page_number = "\u2013"
        _rebuild_field_pages(document, build.field_pages, template)
        return "off", None, None, warnings
    if not build.entries:
        return "computed", None, None, warnings
    if optional_step_allowed is not None and not optional_step_allowed():
        for entry in build.entries:
            entry.page_number = "\u2013"
        _rebuild_field_pages(document, build.field_pages, template)
        set_update_fields(document)
        warnings.append(
            "TOC page-number computation was skipped because the job time budget was "
            "exceeded. Word will update the fields when the document is opened."
        )
        return "pending-in-word", None, None, warnings
    if pdf_text_provider is None and find_soffice() is None:
        for entry in build.entries:
            entry.page_number = "\u2013"
        _rebuild_field_pages(document, build.field_pages, template)
        set_update_fields(document)
        warnings.append("Page numbers could not be calculated because LibreOffice is unavailable. Open the Word file and answer Yes to its update prompt to fill them in.")
        return "pending-in-word", None, None, warnings

    provider = pdf_text_provider or (
        lambda path: default_pdf_text_provider(path, pdf_exporter=pdf_exporter)
    )
    default_provider = pdf_text_provider is None
    work_dir = None

    def convert(round_number: int):
        assert work_dir is not None
        if optional_step_allowed is not None and not optional_step_allowed():
            raise _OptionalStepBudgetExceeded
        path = work_dir / f"toc-pass-{round_number}.docx"
        document.save(str(path))
        try:
            texts = provider(str(path))
        except _OptionalStepBudgetExceeded:
            for entry in build.entries:
                entry.page_number = "\u2013"
            _rebuild_field_pages(document, build.field_pages, template)
            set_update_fields(document)
            warnings.append(
                "TOC page-number computation was skipped because the job time budget was "
                "exceeded. Word will update the fields when the document is opened."
            )
            return "pending-in-word", None, None, warnings
        except Exception as exc:
            raise RuntimeError("contents page conversion failed") from exc
        pdf = path.with_suffix(".pdf") if default_provider else None
        if default_provider and not pdf.is_file():
            raise RuntimeError("LibreOffice did not create the expected PDF")
        return path, pdf, texts

    def map_numbers(texts):
        return compute_page_numbers(
            build.entries, texts, main_body_text=build.main_body_text,
            first_front_text=build.first_front_text, page_titles=build.page_titles,
            main_body_start=template.main_body.start_at,
            front_number_format=template.front_matter.page_number_format,
        )

    try:
        work_dir = Path(tempfile.mkdtemp(prefix=".formatly-toc-", dir=output_docx.parent))
        first_docx, first_pdf, first_texts = convert(1)
        first = map_numbers(first_texts)
        if first.missing:
            for entry in build.entries:
                entry.page_number = first.page_numbers.get(entry.bookmark, "–")
            _rebuild_field_pages(document, build.field_pages, template)
            set_update_fields(document)
            warnings.append("Some contents entries could not be found in PDF text; those page numbers are shown as a dash. Open the Word file and answer Yes to its update prompt to fill them in. Unmatched entries: " + " | ".join(first.missing))
            return "pending-in-word", None, None, warnings
        for entry in build.entries:
            entry.page_number = first.page_numbers[entry.bookmark]
        _rebuild_field_pages(document, build.field_pages, template)
        second_docx, second_pdf, second_texts = convert(2)
        second = map_numbers(second_texts)
        changed = [entry for entry in build.entries
                   if second.page_numbers.get(entry.bookmark) != entry.page_number]
        if second.missing:
            changed.extend(entry for entry in build.entries
                           if entry.text in second.missing and entry not in changed)
        if changed:
            for entry in build.entries:
                entry.page_number = second.page_numbers.get(entry.bookmark, "–")
            _rebuild_field_pages(document, build.field_pages, template)
            third_docx, third_pdf, third_texts = convert(3)
            third = map_numbers(third_texts)
            uncertain = [entry.text for entry in build.entries
                         if third.page_numbers.get(entry.bookmark) != entry.page_number]
            if third.missing:
                uncertain.extend(item for item in third.missing if item not in uncertain)
            if uncertain:
                set_update_fields(document)
                warnings.append("Page numbers may be off by one page after the final layout check: " + " | ".join(uncertain))
            pdf_source = third_pdf
            final_path = third_docx
            final_texts = third_texts
        else:
            pdf_source = second_pdf
            final_path = second_docx
            final_texts = second_texts
        sidecar = output_docx.with_name(f"{output_docx.stem}-toc-preview.pdf") if pdf_source else None
        if pdf_source and pdf_source.is_file():
            shutil.copy2(pdf_source, sidecar)
        document.save(str(output_docx))
        return "computed", sidecar, len(final_texts), warnings
    except Exception as exc:
        for entry in build.entries:
            entry.page_number = "\u2013"
        _rebuild_field_pages(document, build.field_pages, template)
        set_update_fields(document)
        failure_type = type(exc.__cause__ or exc).__name__
        warnings.append(
            "Page numbers could not be calculated because PDF conversion or text extraction "
            f"failed ({failure_type}). Open the Word file and answer Yes to its update "
            "prompt to fill them in."
        )
        return "pending-in-word", None, None, warnings
    finally:
        if work_dir is not None:
            shutil.rmtree(work_dir, ignore_errors=True)
