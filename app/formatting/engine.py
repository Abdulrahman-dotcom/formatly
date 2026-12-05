"""Copy-based DOCX styling using detected structure and template data."""
from __future__ import annotations

import argparse
from dataclasses import dataclass, field
from pathlib import Path
import re
import sys
import tempfile
from typing import Callable

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.shared import Cm, Pt
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from app.analysis.heading_detector import detect_structure
from app.analysis.reader import read_document
from app.analysis.structure import DocumentStructure
from app.errors import FormatError, safe_stage
from app.formatting.styles import (apply_template_styles, ensure_style, safe_paragraph_style,
                                   set_run_font_name)
from app.formatting.sections import apply_document_sections
from app.formatting.front_matter import FrontMatterDetails, build_front_matter
from app.formatting.toc import (ContentsBuildResult, PdfExporter, PdfTextProvider,
                                finalize_page_numbers, prepare_contents,
                                remove_generated_entries)
from app.template_loader import TemplateLoadError, load_template


@dataclass
class FormatCounts:
    headings_level_1: int = 0
    headings_level_2: int = 0
    headings_level_3: int = 0
    body_paragraphs: int = 0
    captions: int = 0
    table_cells: int = 0
    merged_chapter_titles: int = 0
    empty_paragraphs: int = 0
    redundant_page_breaks_removed: int = 0
    sections_created: int = 0
    section_numbering: list[bool] = field(default_factory=list)
    cover_generated: bool = False
    cover_lines_replaced: int = 0
    toc_generated: bool = False
    toc_entries: int = 0
    lists_generated: list[str] = field(default_factory=list)
    toc_page_numbers: str = "off"
    reference_paragraphs: int = 0
    code_listing_paragraphs: int = 0
    equation_paragraphs: int = 0


@dataclass
class FormatResult:
    output_path: Path
    counts: FormatCounts
    warnings: list[str] = field(default_factory=list)
    replaced_cover_lines: list[str] = field(default_factory=list)
    front_matter_omitted_lines: list[str] = field(default_factory=list)
    replaced_toc_lines: list[str] = field(default_factory=list)
    toc_pdf_path: Path | None = None
    toc_pdf_page_count: int | None = None
    structure: DocumentStructure | None = None


_UNSAFE_INLINE_TAGS = {
    "drawing", "pict", "object", "txbxContent", "oMath", "oMathPara",
    "footnoteReference", "endnoteReference", "commentRangeStart", "commentRangeEnd",
    "bookmarkStart", "bookmarkEnd", "permStart", "permEnd", "fldSimple",
    "instrText", "sdt", "altChunk", "customXml", "smartTag",
}
def _local_name(element) -> str:
    return element.tag.rsplit("}", 1)[-1]


def _has_unsupported_content(paragraph: Paragraph) -> bool:
    return any(_local_name(node) in _UNSAFE_INLINE_TAGS
               for node in paragraph._p.iter() if node is not paragraph._p)


def _set_font_on_paragraph(paragraph: Paragraph, font_name: str) -> None:
    for run_element in paragraph._p.xpath(".//w:r"):
        set_run_font_name(Run(run_element, paragraph), font_name)


def _clear_run_direct_formatting(paragraph: Paragraph, *, heading: bool = False) -> None:
    for run_element in paragraph._p.xpath(".//w:r"):
        rpr = run_element.find(qn("w:rPr"))
        if rpr is None:
            continue
        for property_name in ("rFonts", "sz", "szCs", "color"):
            element = rpr.find(qn(f"w:{property_name}"))
            if element is not None:
                rpr.remove(element)
        if heading:
            for property_name in ("b", "bCs", "i", "iCs", "caps", "smallCaps"):
                element = rpr.find(qn(f"w:{property_name}"))
                if element is not None:
                    rpr.remove(element)


def _set_compatibility_mode(document) -> None:
    settings = document.settings._element
    compat = settings.find(qn("w:compat"))
    if compat is None:
        compat = OxmlElement("w:compat")
        settings.append(compat)
    mode_name = qn("w:name")
    for setting in list(compat.findall(qn("w:compatSetting"))):
        if setting.get(mode_name) == "compatibilityMode":
            compat.remove(setting)
    setting = OxmlElement("w:compatSetting")
    setting.set(mode_name, "compatibilityMode")
    setting.set(qn("w:uri"), "http://schemas.microsoft.com/office/word")
    setting.set(qn("w:val"), "15")
    compat.append(setting)


def _clear_paragraph_format(paragraph: Paragraph, *, keep_indents: bool = False) -> None:
    fmt = paragraph.paragraph_format
    fmt.alignment = None
    fmt.line_spacing = None
    fmt.space_before = None
    fmt.space_after = None
    fmt.page_break_before = None
    if not keep_indents:
        fmt.left_indent = None
        fmt.right_indent = None
        fmt.first_line_indent = None


def _is_list_paragraph(paragraph: Paragraph) -> bool:
    ppr = paragraph._p.pPr
    if ppr is not None and ppr.numPr is not None:
        return True
    style_name = safe_paragraph_style(paragraph).name.casefold()
    return style_name.startswith(("list", "bullet", "number"))


def _set_style(paragraph: Paragraph, style_name: str) -> None:
    paragraph.style = ensure_style(paragraph.part, style_name)


def _is_heading_style_name(style_name: str) -> bool:
    folded = style_name.casefold()
    return folded.startswith("heading ") or folded == "formatly front heading"


def _repair_empty_heading_paragraphs(document, warnings: list[str]) -> int:
    repaired = 0
    for paragraph in document.paragraphs:
        if paragraph.text.strip() or not _is_heading_style_name(
                safe_paragraph_style(paragraph).name):
            continue
        _set_style(paragraph, "Normal")
        paragraph.paragraph_format.page_break_before = None
        repaired += 1
    if repaired:
        warnings.append(
            f"Reset {repaired} empty or non-text Heading-style paragraph(s) to Normal."
        )
    assert all(
        paragraph.text.strip() or not _is_heading_style_name(
            safe_paragraph_style(paragraph).name)
        for paragraph in document.paragraphs
    ), "An empty paragraph still has a Heading style after formatting."
    return repaired


def _avoid_page_break_after_empty_heading_run(document, empty_heading_paragraphs: set,
                                              warnings: list[str]) -> int:
    blocks = list(_body_children(document))
    adjusted = 0
    for block_index, (position, kind, paragraph) in enumerate(blocks):
        if (kind != "paragraph" or not paragraph.text.strip()
                or safe_paragraph_style(paragraph).name != "Heading 1"
                or paragraph.paragraph_format.page_break_before is not True):
            continue
        previous_index = block_index - 1
        empty_heading_count = 0
        while previous_index >= 0:
            _, previous_kind, previous = blocks[previous_index]
            if previous_kind != "paragraph" or not _paragraph_is_empty_gap(previous):
                break
            if previous._p in empty_heading_paragraphs:
                empty_heading_count += 1
            previous_index -= 1
        if empty_heading_count < 2:
            continue
        paragraph.paragraph_format.page_break_before = False
        adjusted += 1
    if adjusted:
        warnings.append(
            f"Disabled {adjusted} redundant chapter page break(s) after runs of empty Heading 1 paragraphs."
        )
    return adjusted


def _body_children(document):
    for position, child in enumerate(document.element.body.iterchildren()):
        if isinstance(child, CT_P):
            yield position, "paragraph", Paragraph(child, document)
        elif isinstance(child, CT_Tbl):
            yield position, "table", Table(child, document)
        elif _local_name(child) == "sectPr":
            # Word's required section-properties node is document structure,
            # not user content that needs a warning.
            continue
        else:
            yield position, "unknown", child


_PAGE_BREAK_TYPES = {"page"}
_PARAGRAPH_ANCHORS = {
    "bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd",
    "permStart", "permEnd",
}


def _manual_page_breaks(paragraph: Paragraph):
    """Return page breaks; an untyped break is page-like only in a text-free paragraph."""
    return [break_element for break_element in paragraph._p.xpath(".//w:br")
            if (break_element.get(qn("w:type")) in _PAGE_BREAK_TYPES
                or (break_element.get(qn("w:type")) is None and not paragraph.text.strip()))]


def _is_trailing_page_break(paragraph: Paragraph, target, manual_breaks: set) -> bool:
    nodes = list(paragraph._p.iter())
    try:
        target_index = nodes.index(target)
    except ValueError:
        return False
    for node in nodes[target_index + 1:]:
        local = _local_name(node)
        if local == "lastRenderedPageBreak" or node in manual_breaks:
            continue
        if local == "t":
            if (node.text or "").strip():
                return False
            continue
        if local in _PARAGRAPH_ANCHORS | {"r", "rPr", "pPr", "hyperlink"}:
            continue
        if local == "br":
            # A text-wrapping break after this one means this is not the
            # paragraph's trailing page break.
            return False
        if local == "sectPr":
            return False
        if local in {"p", "proofErr"}:
            continue
        return False
    return True


def _paragraph_is_empty_gap(paragraph: Paragraph) -> bool:
    """Whether a paragraph can be skipped while looking for the next content."""
    if paragraph.text.strip():
        return False
    for node in paragraph._p.iter():
        local = _local_name(node)
        if local in {"p", "pPr", "r", "rPr", "lastRenderedPageBreak"} | _PARAGRAPH_ANCHORS:
            continue
        if local == "t":
            if (node.text or "").strip():
                return False
            continue
        if local == "br" and (node.get(qn("w:type")) in _PAGE_BREAK_TYPES
                               or (node.get(qn("w:type")) is None and not paragraph.text.strip())):
            continue
        if local in _UNSAFE_INLINE_TAGS:
            return False
        if local == "sectPr":
            # Section properties make deletion unsafe, but an otherwise empty
            # break paragraph can still be a gap before the target heading.
            continue
        # Paragraph properties and run properties do not make a blank
        # paragraph content; other elements (tabs, drawings, fields, etc.) do.
        if any(_local_name(parent) in {"pPr", "rPr"}
               for parent in node.iterancestors()):
            continue
        return False
    return True


def _next_content_is_page_start_heading(blocks, block_index: int) -> bool:
    for _, kind, value in blocks[block_index + 1:]:
        if kind != "paragraph":
            return False
        if _paragraph_is_empty_gap(value):
            continue
        style = safe_paragraph_style(value)
        return (style.name == "Heading 1"
                and style.paragraph_format.page_break_before is True)
    return False


def _is_break_only_paragraph(paragraph: Paragraph, page_breaks: set) -> bool:
    ppr = paragraph._p.pPr
    if ppr is not None and ppr.sectPr is not None:
        return False
    for node in paragraph._p.iter():
        local = _local_name(node)
        if node in page_breaks or local == "lastRenderedPageBreak":
            continue
        if local in {"p", "pPr", "r", "rPr"}:
            continue
        if local == "t":
            if (node.text or "").strip():
                return False
            continue
        if any(_local_name(parent) in {"pPr", "rPr"}
               for parent in node.iterancestors()):
            continue
        # Bookmarks, comments, fields, images, tabs, unknown inline elements,
        # and other non-text structures make paragraph deletion unsafe.
        return False
    return True


def _remove_redundant_page_breaks(document, counts: FormatCounts,
                                  warnings: list[str]) -> None:
    blocks = list(_body_children(document))
    for block_index, (_, kind, paragraph) in enumerate(blocks):
        if kind != "paragraph":
            continue
        breaks = _manual_page_breaks(paragraph)
        if not breaks or not _next_content_is_page_start_heading(blocks, block_index):
            continue
        break_set = set(breaks)
        trailing = [break_element for break_element in breaks
                    if _is_trailing_page_break(paragraph, break_element, break_set)]
        if not trailing:
            continue
        break_only = len(trailing) == len(breaks) and _is_break_only_paragraph(paragraph, break_set)
        for break_element in trailing:
            parent = break_element.getparent()
            if parent is not None:
                parent.remove(break_element)
                counts.redundant_page_breaks_removed += 1
        if break_only:
            parent = paragraph._p.getparent()
            if parent is not None:
                parent.remove(paragraph._p)
                if counts.empty_paragraphs:
                    counts.empty_paragraphs -= 1
    if counts.redundant_page_breaks_removed:
        warnings.append(
            f"Removed {counts.redundant_page_breaks_removed} redundant manual page break(s) before Heading 1 paragraphs."
        )


def _style_tables(document, template, warnings: list[str]) -> int:
    seen_cells = set()
    styled = 0
    pending_tables = list(document.tables)
    while pending_tables:
        table = pending_tables.pop()
        for row in table.rows:
            tr_pr = row._tr.get_or_add_trPr()
            if tr_pr.find(qn("w:cantSplit")) is None:
                cant_split = OxmlElement("w:cantSplit")
                tr_pr.append(cant_split)
            for cell in row.cells:
                cell_key = cell._tc
                if cell_key in seen_cells:
                    continue
                seen_cells.add(cell_key)
                styled += 1
                pending_tables.extend(cell.tables)
                for paragraph in cell.paragraphs:
                    if _has_unsupported_content(paragraph):
                        warnings.append("A table cell contains unsupported Word content; that paragraph was left unchanged.")
                        continue
                    for run_element in paragraph._p.xpath(".//w:r"):
                        run = Run(run_element, paragraph)
                        set_run_font_name(run, template.body.font_name)
                        run.font.size = Pt(template.body.font_size_pt)
                    paragraph.paragraph_format.line_spacing = template.tables.line_spacing
                    paragraph.paragraph_format.space_after = Pt(template.tables.space_after_pt)
                    paragraph.paragraph_format.first_line_indent = Cm(template.tables.first_line_indent_cm)
    return styled


def _normalize_heading_hierarchy(structure: DocumentStructure) -> list[str]:
    """Prevent skipped heading levels and duplicate positions without rewriting text."""
    warnings: list[str] = []
    seen_positions: set[int] = set()
    previous_level = 0
    for heading in sorted(structure.headings, key=lambda item: item.position):
        if heading.position in seen_positions:
            continue
        seen_positions.add(heading.position)
        original_level = heading.level
        if heading.level < 1:
            heading.level = 1
        if heading.level > 3:
            heading.level = 3
        if previous_level and heading.level > previous_level + 1:
            heading.level = previous_level + 1
            warnings.append(
                f"Heading '{heading.text[:80]}' was demoted from level {original_level} "
                f"to {heading.level} to avoid a skipped level."
            )
        previous_level = heading.level
    return warnings


def _style_references(document, template, warnings: list[str]) -> int:
    heading_text = template.references.heading_text.strip().casefold()
    in_references = False
    styled = 0
    for paragraph in document.paragraphs:
        text = paragraph.text.strip()
        if text.casefold() == heading_text:
            in_references = True
            continue
        if in_references:
            folded = text.casefold()
            if re.match(r"^(appendix(?:\s+[a-z0-9])?|references?|bibliography)\b", folded):
                in_references = False
                continue
            if not text:
                continue
            if _has_unsupported_content(paragraph):
                warnings.append(
                    "A reference entry contains unsupported Word content and was left unchanged."
                )
                continue
            paragraph.paragraph_format.left_indent = Cm(
                template.references.hanging_indent_cm
            )
            paragraph.paragraph_format.first_line_indent = Cm(
                -template.references.hanging_indent_cm
            )
            paragraph.paragraph_format.line_spacing = template.references.line_spacing
            paragraph.paragraph_format.space_after = Pt(template.references.space_after_pt)
            _set_font_on_paragraph(paragraph, template.body.font_name)
            styled += 1
    return styled


def _style_code_and_equations(document, template, warnings: list[str]) -> tuple[int, int]:
    code_count = 0
    equation_count = 0
    for paragraph in document.paragraphs:
        style_name = safe_paragraph_style(paragraph).name.casefold()
        is_code = (
            "code" in style_name or "listing" in style_name
            or "code" in paragraph.text.casefold() and len(paragraph.text.strip()) < 40
        )
        if is_code:
            for run_element in paragraph._p.xpath(".//w:r"):
                set_run_font_name(Run(run_element, paragraph),
                                  template.code_listing.font_name)
                Run(run_element, paragraph).font.size = Pt(
                    template.code_listing.font_size_pt
                )
            paragraph.paragraph_format.line_spacing = template.code_listing.line_spacing
            code_count += 1

        has_equation = bool(paragraph._p.xpath(".//m:oMath|.//m:oMathPara"))
        if has_equation:
            alignment = {
                "left": WD_ALIGN_PARAGRAPH.LEFT,
                "center": WD_ALIGN_PARAGRAPH.CENTER,
                "right": WD_ALIGN_PARAGRAPH.RIGHT,
            }[template.equations.alignment]
            paragraph.alignment = alignment
            equation_count += 1
    return code_count, equation_count


def _cover_positions(structure: DocumentStructure, paragraphs: dict[int, Paragraph]) -> set[int]:
    """Match reported cover text in document order, retaining duplicate lines."""
    positions: set[int] = set()
    cursor = -1
    if structure.title:
        for position in sorted(paragraphs):
            if paragraphs[position].text.strip() == structure.title.strip():
                positions.add(position)
                cursor = position
                break
    for expected in structure.cover_page_lines:
        for position in sorted(paragraphs):
            if position <= cursor:
                continue
            lines = [line.strip() for line in paragraphs[position].text.splitlines()]
            if expected in lines:
                positions.add(position)
                cursor = position
                break
    return positions


def _merge_split_heading(heading, paragraphs: dict[int, Paragraph], warnings: list[str]) -> bool:
    if len(heading.positions) < 2:
        return False
    if heading.positions[1] != heading.positions[0] + 1:
        warnings.append(f"Split chapter heading has intervening content and was not merged: {heading.text}")
        return False
    first = paragraphs.get(heading.positions[0])
    following = paragraphs.get(heading.positions[1])
    if first is None or following is None or first._p.getparent() is not following._p.getparent():
        warnings.append(f"Could not safely merge split chapter heading: {heading.text}")
        return False
    if _has_unsupported_content(first) or _has_unsupported_content(following):
        warnings.append(f"Split chapter heading contains unsupported content and was not merged: {heading.text}")
        return False
    if following._p.xpath(".//w:hyperlink"):
        warnings.append(f"Split chapter title contains a hyperlink and was not merged: {heading.text}")
        return False
    run = first.add_run()
    run.add_break()
    run.add_text(following.text)
    following._p.getparent().remove(following._p)
    return True


def _caption_location_warnings(document, structure: DocumentStructure, warnings: list[str], template) -> None:
    blocks = list(_body_children(document))
    paragraph_by_position = {pos: value for pos, kind, value in blocks if kind == "paragraph"}
    table_positions = {pos for pos, kind, _ in blocks if kind == "table"}
    caption_positions = {caption.position: caption for caption in structure.captions}
    for pos, caption in caption_positions.items():
        kind = caption.facts.get("caption_type")
        if kind == "figure" and template.captions.figure_caption_position == "below":
            has_image_next = any(_has_unsupported_content(p) and p._p.xpath(".//w:drawing")
                                 for p in [paragraph_by_position.get(pos + 1)] if p is not None)
            if not has_image_next:
                warnings.append(f"Figure caption at paragraph {pos} is not followed by a visible image; it was not moved.")
        elif kind == "figure" and template.captions.figure_caption_position == "above":
            has_image_previous = any(_has_unsupported_content(p) and p._p.xpath(".//w:drawing")
                                     for p in [paragraph_by_position.get(pos - 1)] if p is not None)
            if not has_image_previous:
                warnings.append(f"Figure caption at paragraph {pos} is not preceded by a visible image; it was not moved.")
        elif kind == "table" and template.captions.table_caption_position == "below":
            if pos - 1 not in table_positions:
                warnings.append(f"Table caption at paragraph {pos} is not directly below a table; it was not moved.")
        elif kind == "table" and template.captions.table_caption_position == "above":
            if pos + 1 not in table_positions:
                warnings.append(f"Table caption at paragraph {pos} is not directly above a table; it was not moved.")


def _format_document_impl(input_path: str | Path, template_id: str,
                          output_path: str | Path | None = None, *, cover_mode: str = "keep",
                          details: FrontMatterDetails | None = None, toc_mode: str = "generate",
                          toc_pdf_text_provider: PdfTextProvider | None = None,
                          toc_pdf_exporter: PdfExporter | None = None,
                          optional_step_allowed: Callable[[], bool] | None = None,
                          stage_callback: Callable[[str], None] | None = None) -> FormatResult:
    """Format a new copy of a DOCX, leaving its input file untouched."""
    mark_stage = stage_callback or (lambda _stage: None)
    source = Path(input_path)
    mark_stage("read")
    if source.suffix.casefold() != ".docx":
        raise ValueError("Please choose a .docx Word document.")
    if not source.is_file():
        raise FileNotFoundError(f"File not found: {source}")
    if source.stat().st_size == 0:
        raise ValueError("The .docx file is empty (0 bytes).")
    mark_stage("format")
    template = load_template(template_id)
    if cover_mode not in {"keep", "generate"}:
        raise ValueError("cover_mode must be 'keep' or 'generate'.")
    if toc_mode not in {"keep", "generate"}:
        raise ValueError("toc_mode must be 'keep' or 'generate'.")
    mark_stage("read")
    try:
        document = Document(str(source))
    except Exception as exc:
        # The analysis reader gives the project's friendly damaged/password message.
        read_document(source)
        raise ValueError("The file is damaged or password-protected.") from exc

    mark_stage("format")
    destination = (Path(output_path) if output_path is not None else
                   Path(__file__).resolve().parents[2] / "storage" / "outputs" /
                   f"{source.stem}-formatted.docx")
    if destination.resolve() == source.resolve():
        raise ValueError("The output path must be different from the uploaded input file.")
    mark_stage("detect")
    had_generated_toc = toc_mode == "generate" and remove_generated_entries(document)
    if had_generated_toc:
        destination.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.NamedTemporaryFile(prefix="formatly-analysis-", suffix=".docx",
                                         dir=destination.parent, delete=False) as temporary:
            analysis_path = Path(temporary.name)
        try:
            document.save(str(analysis_path))
            mark_stage("detect")
            structure = detect_structure(analysis_path)
        finally:
            analysis_path.unlink(missing_ok=True)
    else:
        mark_stage("detect")
        structure = detect_structure(source)
    warnings: list[str] = []
    warnings.extend(_normalize_heading_hierarchy(structure))
    counts = FormatCounts(
        headings_level_1=sum(h.level == 1 for h in structure.headings),
        headings_level_2=sum(h.level == 2 for h in structure.headings),
        headings_level_3=sum(h.level == 3 for h in structure.headings),
        captions=len(structure.captions),
    )
    mark_stage("format")
    apply_template_styles(document, template)
    _set_compatibility_mode(document)
    code_count, equation_count = _style_code_and_equations(document, template, warnings)
    counts.code_listing_paragraphs = code_count
    counts.equation_paragraphs = equation_count
    blocks = list(_body_children(document))
    paragraphs = {pos: value for pos, kind, value in blocks if kind == "paragraph"}
    empty_heading_paragraphs = {
        paragraph._p for paragraph in paragraphs.values()
        if not paragraph.text.strip()
        and _is_heading_style_name(safe_paragraph_style(paragraph).name)
    }
    for pos, kind, value in blocks:
        if kind == "unknown":
            warnings.append(f"Unsupported document element at position {pos} was left unchanged.")
    for section in document.sections:
        for label, story in (("header", section.header), ("footer", section.footer)):
            paragraphs_with_content = any(
                paragraph.text.strip() or _has_unsupported_content(paragraph)
                for paragraph in story.paragraphs
            )
            tables_with_content = any(cell.text.strip() for table in story.tables
                                      for row in table.rows for cell in row.cells)
            if label == "header" and (paragraphs_with_content or tables_with_content):
                warnings.append("Existing header content was left unchanged.")
    cover_positions = _cover_positions(structure, paragraphs)
    if structure.cover_lines:
        warnings.append(f"Cover page: {structure.cover_lines} line(s) identified; title and cover formatting were preserved.")
    if structure.needs_review:
        warnings.append(f"{len(structure.needs_review)} uncertain item(s) were left unchanged for review.")

    heading_by_position = {}
    for heading in structure.headings:
        for position in heading.positions:
            heading_by_position[position] = heading
    front_back = {item.position for item in structure.front_matter + structure.back_matter}
    caption_positions = {item.position for item in structure.captions}
    run_cleanup: list[tuple[Paragraph, bool]] = []
    title_positions: set[int] = set()
    if structure.title:
        for pos, paragraph in paragraphs.items():
            if paragraph.text.strip() == structure.title.strip():
                title_positions.add(pos)
                break
    # Check original caption adjacency before any safe chapter-paragraph merge
    # changes the body's child positions.
    _caption_location_warnings(document, structure, warnings, template)
    for heading in structure.headings:
        if _merge_split_heading(heading, paragraphs, warnings):
            counts.merged_chapter_titles += 1
            # Removed position should not be processed below.
            paragraphs.pop(heading.positions[1], None)

    for pos, paragraph in list(paragraphs.items()):
        if toc_mode == "keep" and safe_paragraph_style(paragraph).name == "Formatly TOC":
            continue
        if not paragraph.text.strip():
            counts.empty_paragraphs += 1
            paragraph.paragraph_format.page_break_before = None
            if not _has_unsupported_content(paragraph):
                paragraph.paragraph_format.line_spacing = (
                    template.body.empty_paragraph_line_spacing
                )
                paragraph.paragraph_format.space_before = Pt(
                    template.body.empty_paragraph_space_before_pt
                )
                paragraph.paragraph_format.space_after = Pt(
                    template.body.empty_paragraph_space_after_pt
                )
            else:
                warnings.append(f"An empty-looking paragraph at position {pos} contains unsupported content and was left unchanged.")
            continue
        if _has_unsupported_content(paragraph):
            heading = heading_by_position.get(pos)
            if heading is not None or pos in front_back or pos in caption_positions:
                if pos in front_back:
                    is_front_heading = pos in {item.position for item in structure.front_matter}
                    if is_front_heading:
                        _set_style(paragraph, "Formatly Front Heading")
                    else:
                        _set_style(paragraph, "Heading 1")
                elif pos in caption_positions:
                    caption_type = next(item.facts.get("caption_type") for item in structure.captions
                                        if item.position == pos)
                    _set_style(paragraph, "Formatly Figure Caption" if caption_type == "figure"
                               else "Formatly Table Caption")
                run_cleanup.append((paragraph, True))
            elif pos not in title_positions and pos not in cover_positions:
                run_cleanup.append((paragraph, False))
            warnings.append(f"Paragraph at position {pos} contains unsupported Word content; it was left unchanged.")
            continue
        heading = heading_by_position.get(pos)
        if heading is not None:
            _set_style(paragraph, f"Heading {heading.level}")
            _clear_paragraph_format(paragraph)
            if heading.level == 1:
                # Store the template's chapter break on each chapter paragraph.
                # Word can then honor it even when the source paragraph carried
                # direct formatting that would otherwise mask the style value.
                paragraph.paragraph_format.page_break_before = (
                    template.headings.level_1.page_break_before
                )
            run_cleanup.append((paragraph, True))
            continue
        if pos in front_back:
            is_front_heading = pos in {item.position for item in structure.front_matter}
            if is_front_heading:
                _set_style(paragraph, "Formatly Front Heading")
            else:
                _set_style(paragraph, "Heading 1")
            _clear_paragraph_format(paragraph)
            run_cleanup.append((paragraph, True))
            continue
        is_caption = pos in caption_positions
        caption_type = None
        if pos in caption_positions:
            caption_type = next(item.facts.get("caption_type") for item in structure.captions
                                if item.position == pos)
        elif re.match(r"^figure\s+\d", paragraph.text.strip(), re.I):
            is_caption = True
            caption_type = "figure"
        elif re.match(r"^table\s+\d", paragraph.text.strip(), re.I):
            is_caption = True
            caption_type = "table"
        if is_caption:
            _set_style(paragraph, "Formatly Figure Caption" if caption_type == "figure"
                       else "Formatly Table Caption")
            _clear_paragraph_format(paragraph)
            run_cleanup.append((paragraph, True))
            continue
        if pos in title_positions or pos in cover_positions:
            if pos in cover_positions:
                if _is_heading_style_name(safe_paragraph_style(paragraph).name):
                    _set_style(paragraph, "Normal")
                paragraph.paragraph_format.page_break_before = None
            _set_font_on_paragraph(paragraph, template.body.font_name)
            continue
        style_name = safe_paragraph_style(paragraph).name.casefold()
        if "code" in style_name or "listing" in style_name:
            continue
        list_paragraph = _is_list_paragraph(paragraph)
        if not list_paragraph or safe_paragraph_style(paragraph).name.casefold() == "normal":
            _set_style(paragraph, "Normal")
        if list_paragraph:
            # Preserve list indentation and numbering while applying body rhythm.
            paragraph.paragraph_format.line_spacing = template.body.line_spacing
            paragraph.paragraph_format.space_before = None
            paragraph.paragraph_format.space_after = Pt(template.body.space_after_pt)
            paragraph.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY if template.body.alignment == "justify" else WD_ALIGN_PARAGRAPH.LEFT
        else:
            _clear_paragraph_format(paragraph)
        run_cleanup.append((paragraph, False))
        counts.body_paragraphs += 1
    counts.table_cells = _style_tables(document, template, warnings)
    counts.reference_paragraphs = _style_references(document, template, warnings)
    # Final pass: no later formatting operation may restore direct font
    # properties on body, heading, section-heading, or caption runs.
    for paragraph, is_heading in run_cleanup:
        _clear_run_direct_formatting(paragraph, heading=is_heading)
    _repair_empty_heading_paragraphs(document, warnings)
    _avoid_page_break_after_empty_heading_run(document, empty_heading_paragraphs, warnings)
    # Heading styles now identify which author page breaks are redundant.
    _remove_redundant_page_breaks(document, counts, warnings)
    if counts.empty_paragraphs:
        warnings.append(f"Kept {counts.empty_paragraphs} empty paragraph(s) in place.")
    replaced_cover_lines: list[str] = []
    omitted_lines: list[str] = []
    if cover_mode == "generate":
        mark_stage("front_matter")
        front_result = build_front_matter(document, template, details, structure)
        warnings.extend(front_result.warnings)
        counts.cover_generated = front_result.generated
        counts.cover_lines_replaced = len(front_result.replaced_cover_lines)
        replaced_cover_lines = front_result.replaced_cover_lines
        omitted_lines = front_result.omitted_lines
    replaced_toc_lines: list[str] = []
    toc_pdf_path = None
    toc_pdf_page_count = None
    contents_result = ContentsBuildResult()
    if toc_mode == "generate":
        contents_result = prepare_contents(document, template, structure, paragraphs)
        warnings.extend(contents_result.warnings)
        counts.toc_generated = contents_result.toc_generated
        counts.toc_entries = contents_result.toc_entries
        counts.lists_generated = contents_result.lists_generated
        replaced_toc_lines = contents_result.replaced_toc_lines
    section_structure = structure
    section_paragraphs = paragraphs
    if (toc_mode == "generate" and contents_result.first_generated_heading is not None
            and structure.front_matter):
        original_first = min(structure.front_matter, key=lambda item: item.position)
        children_now = list(document.element.body.iterchildren())
        generated_before_front = (children_now.index(contents_result.first_generated_heading._p)
                                  < children_now.index(paragraphs[original_first.position]._p))
        if generated_before_front:
            from dataclasses import replace
            from app.analysis.structure import Section
            section_structure = replace(
                structure,
                front_matter=[Section(contents_result.page_titles[0],
                                      "table of contents", -1), *structure.front_matter],
            )
            section_paragraphs = dict(paragraphs)
            section_paragraphs[-1] = contents_result.first_generated_heading
    elif toc_mode == "generate" and contents_result.first_generated_heading is not None:
        from dataclasses import replace
        from app.analysis.structure import Section
        section_structure = replace(
            structure,
            front_matter=[Section(contents_result.page_titles[0], "table of contents", -1)],
        )
        section_paragraphs = dict(paragraphs)
        section_paragraphs[-1] = contents_result.first_generated_heading
    mark_stage("sections")
    section_result = apply_document_sections(document, section_structure, template,
                                             section_paragraphs, warnings)
    counts.sections_created = section_result.sections_created
    counts.section_numbering = section_result.section_numbering
    mark_stage("format")
    destination.parent.mkdir(parents=True, exist_ok=True)
    if toc_mode == "generate" and contents_result.field_pages:
        mark_stage("pdf")
        status, toc_pdf_path, toc_pdf_page_count, toc_warnings = finalize_page_numbers(
            document, contents_result, template, destination,
            pdf_text_provider=toc_pdf_text_provider,
            pdf_exporter=toc_pdf_exporter,
            optional_step_allowed=optional_step_allowed,
        )
        counts.toc_page_numbers = status
        warnings.extend(toc_warnings)
    else:
        counts.toc_page_numbers = "off"
    mark_stage("format")
    document.save(str(destination))
    return FormatResult(destination, counts, warnings, replaced_cover_lines, omitted_lines,
                        replaced_toc_lines, toc_pdf_path, toc_pdf_page_count, structure)


def format_document(input_path: str | Path, template_id: str,
                    output_path: str | Path | None = None, *, cover_mode: str = "keep",
                    details: FrontMatterDetails | None = None, toc_mode: str = "generate",
                    toc_pdf_text_provider: PdfTextProvider | None = None,
                    toc_pdf_exporter: PdfExporter | None = None,
                    optional_step_allowed: Callable[[], bool] | None = None,
                    stage_callback: Callable[[str], None] | None = None) -> FormatResult:
    """Format a copy and attach the active stage to any processing failure."""
    current_stage = "read"

    def mark_stage(stage: str) -> None:
        nonlocal current_stage
        current_stage = safe_stage(stage)
        if stage_callback is not None:
            stage_callback(current_stage)

    try:
        return _format_document_impl(
            input_path, template_id, output_path, cover_mode=cover_mode,
            details=details, toc_mode=toc_mode,
            toc_pdf_text_provider=toc_pdf_text_provider,
            toc_pdf_exporter=toc_pdf_exporter,
            optional_step_allowed=optional_step_allowed,
            stage_callback=mark_stage,
        )
    except FormatError as exc:
        if exc.stage == current_stage:
            raise
        raise FormatError(str(exc), stage=current_stage) from exc
    except Exception as exc:
        raise FormatError(str(exc), stage=current_stage) from exc


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Apply a Formatly template to a copy of a Word document")
    parser.add_argument("document", type=Path)
    parser.add_argument("--template", required=True, help="template id, such as general-academic")
    parser.add_argument("--output", type=Path, help="output DOCX path")
    parser.add_argument("--cover", choices=("keep", "generate"), default="keep")
    parser.add_argument("--title")
    parser.add_argument("--author")
    parser.add_argument("--matric")
    parser.add_argument("--department")
    parser.add_argument("--faculty")
    parser.add_argument("--institution")
    parser.add_argument("--degree")
    parser.add_argument("--supervisor")
    parser.add_argument("--month-year")
    parser.add_argument("--toc", choices=("generate", "keep"), default="generate")
    args = parser.parse_args(argv)
    try:
        detail_values = {"title": args.title, "author": args.author,
                         "matric_number": args.matric, "department": args.department,
                         "faculty": args.faculty, "institution": args.institution,
                         "degree": args.degree, "supervisor": args.supervisor,
                         "month_year": args.month_year}
        details = FrontMatterDetails(**detail_values) if args.cover == "generate" else None
        result = format_document(args.document, args.template, args.output,
                                 cover_mode=args.cover, details=details, toc_mode=args.toc)
    except (ValueError, OSError, TemplateLoadError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    counts = result.counts
    print(f"Headings: level 1: {counts.headings_level_1}, level 2: {counts.headings_level_2}, level 3: {counts.headings_level_3}")
    print(f"Body paragraphs: {counts.body_paragraphs}")
    print(f"Captions: {counts.captions}; table cells: {counts.table_cells}; merged chapter titles: {counts.merged_chapter_titles}; redundant page breaks removed: {counts.redundant_page_breaks_removed}")
    print(f"Sections: {counts.sections_created}; page numbers by section: {counts.section_numbering}")
    print(f"Cover generated: {counts.cover_generated}; replaced cover lines: {counts.cover_lines_replaced}")
    print(f"TOC generated: {counts.toc_generated}; entries: {counts.toc_entries}; page numbers: {counts.toc_page_numbers}")
    if result.toc_pdf_path:
        print(f"TOC PDF: {result.toc_pdf_path}")
    for warning in result.warnings:
        print(f"Warning: {warning}")
    print(f"Output: {result.output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
