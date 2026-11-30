"""Apply template data to the document's built-in Word styles."""
from __future__ import annotations

from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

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


def _set_style_font(style, *, name: str, size: float, bold=None, italic=None, all_caps=None) -> None:
    style.font.name = name
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.italic = italic
    style.font.all_caps = all_caps
    rpr = style._element.get_or_add_rPr()
    fonts = rpr.rFonts
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.insert(0, fonts)
    for key in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn(f"w:{key}"), name)
    for key in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        fonts.attrib.pop(qn(f"w:{key}"), None)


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
    normal = styles["Normal"]
    _set_style_font(normal, name=template.body.font_name, size=template.body.font_size_pt)
    normal.paragraph_format.alignment = _ALIGNMENTS[template.body.alignment]
    normal.paragraph_format.line_spacing = template.body.line_spacing
    normal.paragraph_format.space_after = Pt(template.body.space_after_pt)
    normal.paragraph_format.first_line_indent = Mm(template.body.first_line_indent_cm * 10)

    for level, style_name in ((template.headings.level_1, "Heading 1"),
                              (template.headings.level_2, "Heading 2"),
                              (template.headings.level_3, "Heading 3")):
        style = styles[style_name]
        _set_style_font(style, name=level.font_name, size=level.font_size_pt,
                        bold=level.bold, italic=level.italic, all_caps=level.all_caps)
        style.paragraph_format.alignment = _ALIGNMENTS[level.alignment]
        style.paragraph_format.space_before = Pt(level.space_before_pt)
        style.paragraph_format.space_after = Pt(level.space_after_pt)
        style.paragraph_format.page_break_before = level.page_break_before
        color = style._element.get_or_add_rPr().find(qn("w:color"))
        if color is None:
            color = OxmlElement("w:color")
            style._element.get_or_add_rPr().append(color)
        color.set(qn("w:val"), "auto")

    caption = styles["Caption"]
    if caption.type != WD_STYLE_TYPE.PARAGRAPH:
        raise ValueError("Word Caption style is not a paragraph style.")
    _set_style_font(caption, name=template.body.font_name,
                    size=template.captions.font_size_pt,
                    bold=template.captions.bold, italic=template.captions.italic)
    caption.paragraph_format.alignment = _ALIGNMENTS[template.captions.alignment]
    caption.paragraph_format.line_spacing = template.body.line_spacing
    caption.paragraph_format.space_after = Pt(template.body.space_after_pt)
