"""Apply template data to the document's built-in Word styles."""
from __future__ import annotations

from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt

from app.template_loader import Template


_ALIGNMENTS = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}
_PAPER_MM = {
    "A4": (210, 297), "A3": (297, 420), "A5": (148, 210),
    "Letter": (215.9, 279.4), "Legal": (215.9, 355.6),
}
_STYLE_PRIORITIES = {
    "Heading 1": 9,
    "Heading 2": 10,
    "Heading 3": 11,
    "Caption": 35,
}


def ensure_style(document, name: str, style_type=WD_STYLE_TYPE.PARAGRAPH,
                 base: str | None = "Normal", next_style: str | None = None,
                 outline_level: int | None = None):
    """Return a style by name, creating missing styles with Word-compatible IDs."""
    styles = document.styles
    try:
        style = styles[name]
    except KeyError:
        style = styles.add_style(name, style_type)
    if style.type != style_type:
        raise ValueError(f"Word style '{name}' is not of the expected type.")

    if base is not None and name != base:
        style.base_style = ensure_style(document, base, style_type)
    if next_style is not None:
        style.next_paragraph_style = ensure_style(document, next_style, style_type)
    if style_type == WD_STYLE_TYPE.PARAGRAPH:
        style.quick_style = True
        style.priority = _STYLE_PRIORITIES.get(name, style.priority)
    if outline_level is not None:
        if not 0 <= outline_level <= 8:
            raise ValueError("outline_level must be between 0 and 8.")
        ppr = style._element.get_or_add_pPr()
        outline = ppr.find(qn("w:outlineLvl"))
        if outline is None:
            outline = OxmlElement("w:outlineLvl")
            ppr.append(outline)
        outline.set(qn("w:val"), str(outline_level))
    return style


def safe_paragraph_style(paragraph):
    """Return a paragraph style, falling back safely for undefined style IDs."""
    try:
        return paragraph.style
    except KeyError:
        return ensure_style(paragraph.part, "Normal", base=None)


def set_run_font_name(run, font_name: str) -> None:
    """Set both western and East Asian font names on a run."""
    run.font.name = font_name
    rpr = run._element.get_or_add_rPr()
    fonts = rpr.rFonts
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.insert(0, fonts)
    for key in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn(f"w:{key}"), font_name)
    for key in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        fonts.attrib.pop(qn(f"w:{key}"), None)


def _set_style_font_families(style, font_name: str) -> None:
    rpr = style._element.get_or_add_rPr()
    fonts = rpr.rFonts
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.insert(0, fonts)
    for key in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn(f"w:{key}"), font_name)
    for key in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        fonts.attrib.pop(qn(f"w:{key}"), None)


def _set_color(rpr, *, black: bool) -> None:
    color = rpr.find(qn("w:color"))
    if color is None and black:
        color = OxmlElement("w:color")
        rpr.insert_element_before(
            color, "w:spacing", "w:w", "w:kern", "w:position", "w:sz", "w:szCs",
            "w:highlight", "w:u", "w:effect", "w:bdr", "w:shd", "w:fitText",
            "w:vertAlign", "w:rtl", "w:cs", "w:em", "w:lang",
            "w:eastAsiaLayout", "w:specVanish", "w:oMath", "w:rPrChange",
        )
    if color is None:
        return
    for key in ("themeColor", "themeShade", "themeTint"):
        color.attrib.pop(qn(f"w:{key}"), None)
    if black:
        color.set(qn("w:val"), "000000")


def _set_style_color(style, *, black: bool) -> None:
    _set_color(style._element.get_or_add_rPr(), black=black)


def _set_style_font(style, *, name: str, size: float, bold=None, italic=None, all_caps=None) -> None:
    style.font.name = name
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.italic = italic
    style.font.all_caps = all_caps
    _set_style_font_families(style, name)


def _configure_doc_defaults(styles, font_name: str) -> None:
    """Remove theme font selection from document defaults and set template fonts."""
    root = styles.element
    defaults = root.find(qn("w:docDefaults"))
    if defaults is None:
        defaults = OxmlElement("w:docDefaults")
        root.insert(0, defaults)
    run_defaults = defaults.find(qn("w:rPrDefault"))
    if run_defaults is None:
        run_defaults = OxmlElement("w:rPrDefault")
        defaults.append(run_defaults)
    rpr = run_defaults.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        run_defaults.append(rpr)
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.insert(0, fonts)
    for key in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn(f"w:{key}"), font_name)
    for key in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        fonts.attrib.pop(qn(f"w:{key}"), None)
    _set_color(rpr, black=True)


def _iter_document_paragraphs(document):
    yield from document.paragraphs
    pending = list(document.tables)
    visited_cells = set()
    while pending:
        table = pending.pop()
        for row in table.rows:
            for cell in row.cells:
                if cell._tc in visited_cells:
                    continue
                visited_cells.add(cell._tc)
                yield from cell.paragraphs
                pending.extend(cell.tables)


def configure_page(document, template: Template) -> None:
    width, height = _PAPER_MM[template.page.size]
    if template.page.orientation == "landscape":
        width, height = height, width
    for section in document.sections:
        section.orientation = WD_ORIENT.LANDSCAPE if template.page.orientation == "landscape" else WD_ORIENT.PORTRAIT
        section.page_width = Mm(width)
        section.page_height = Mm(height)
        section.top_margin = Mm(template.margins_cm.top * 10)
        section.bottom_margin = Mm(template.margins_cm.bottom * 10)
        section.left_margin = Mm(template.margins_cm.left * 10)
        section.right_margin = Mm(template.margins_cm.right * 10)


def apply_template_styles(document, template: Template) -> None:
    """Configure page geometry and Normal, Heading 1-3, and Caption styles."""
    configure_page(document, template)
    styles = document.styles
    _configure_doc_defaults(styles, template.body.font_name)
    normal = ensure_style(document, "Normal", base=None)
    _set_style_font(normal, name=template.body.font_name, size=template.body.font_size_pt)
    normal.paragraph_format.alignment = _ALIGNMENTS[template.body.alignment]
    normal.paragraph_format.line_spacing = template.body.line_spacing
    normal.paragraph_format.space_after = Pt(template.body.space_after_pt)
    normal.paragraph_format.first_line_indent = Mm(template.body.first_line_indent_cm * 10)

    for outline_level, level, style_name in (
            (0, template.headings.level_1, "Heading 1"),
            (1, template.headings.level_2, "Heading 2"),
            (2, template.headings.level_3, "Heading 3")):
        style = ensure_style(document, style_name, base="Normal",
                             next_style="Normal", outline_level=outline_level)
        _set_style_font(style, name=level.font_name, size=level.font_size_pt,
                        bold=level.bold, italic=level.italic, all_caps=level.all_caps)
        style.paragraph_format.alignment = _ALIGNMENTS[level.alignment]
        style.paragraph_format.space_before = Pt(level.space_before_pt)
        style.paragraph_format.space_after = Pt(level.space_after_pt)
        style.paragraph_format.line_spacing = level.line_spacing
        style.paragraph_format.page_break_before = level.page_break_before
        style.paragraph_format.keep_with_next = True
        style.paragraph_format.keep_together = True
        _set_style_color(style, black=True)

    caption = ensure_style(document, "Caption", base="Normal")
    if caption.type != WD_STYLE_TYPE.PARAGRAPH:
        raise ValueError("Word Caption style is not a paragraph style.")
    _set_style_font(caption, name=template.body.font_name,
                    size=template.captions.font_size_pt,
                    bold=template.captions.bold, italic=template.captions.italic)
    caption.paragraph_format.alignment = _ALIGNMENTS[template.captions.alignment]
    caption.paragraph_format.line_spacing = template.body.line_spacing
    caption.paragraph_format.space_after = Pt(template.body.space_after_pt)
    _set_style_color(caption, black=True)
    _set_style_color(normal, black=True)

    # Preserve the other built-in styles' existing size and emphasis settings,
    # but remove theme font/color choices when the source document uses them.
    used_style_ids = {safe_paragraph_style(paragraph).style_id
                      for paragraph in _iter_document_paragraphs(document)}
    for style_name in ("Title", "Subtitle", *(f"Heading {level}" for level in range(4, 10))):
        style = ensure_style(document, style_name, base=None)
        if style.style_id in used_style_ids:
            _set_style_font_families(style, template.body.font_name)
            _set_style_color(style, black=True)

    for name, parent_name in (("Formatly Figure Caption", "Caption"),
                              ("Formatly Table Caption", "Caption"),
                              ("Formatly Front Heading", "Heading 1"),
                              ("Formatly TOC", "Normal")):
        ensure_style(document, name, base=parent_name)
    front_heading = ensure_style(document, "Formatly Front Heading", base="Heading 1")
    front_settings = template.headings.level_1
    _set_style_font(front_heading, name=front_settings.font_name,
                    size=front_settings.font_size_pt, bold=front_settings.bold,
                    italic=front_settings.italic, all_caps=front_settings.all_caps)
    front_heading.paragraph_format.alignment = _ALIGNMENTS[front_settings.alignment]
    front_heading.paragraph_format.space_before = Pt(front_settings.space_before_pt)
    front_heading.paragraph_format.space_after = Pt(front_settings.space_after_pt)
    front_heading.paragraph_format.line_spacing = front_settings.line_spacing
    front_heading.paragraph_format.page_break_before = front_settings.page_break_before
    front_heading.paragraph_format.keep_with_next = True
    front_heading.paragraph_format.keep_together = True
    _set_style_color(front_heading, black=True)
    toc_style = ensure_style(document, "Formatly TOC")
    _set_style_font(toc_style, name=template.body.font_name,
                    size=template.table_of_contents.entry_font_size_pt)
    toc_style.paragraph_format.line_spacing = template.table_of_contents.entry_line_spacing
    toc_style.paragraph_format.space_after = Pt(template.table_of_contents.space_after_pt)
    _set_style_color(toc_style, black=True)
