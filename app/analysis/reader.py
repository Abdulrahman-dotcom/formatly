"""Read formatting facts from a Word document without changing it."""
from __future__ import annotations

from io import BytesIO
from pathlib import Path
import re
from typing import Any

from docx import Document
from docx.document import Document as DocumentObject
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.table import Table
from docx.text.paragraph import Paragraph


def _paragraph_facts(paragraph: Paragraph, position: int, *, in_table: bool = False) -> dict[str, Any]:
    text = paragraph.text.strip()
    try:
        style = paragraph.style
    except KeyError:
        style = None
    sizes = [run.font.size.pt for run in paragraph.runs if run.text.strip() and run.font.size]
    if not sizes and style and style.font.size:
        sizes = [style.font.size.pt]
    direct_bold = [run.bold for run in paragraph.runs if run.text.strip()]
    direct_italic = [run.italic for run in paragraph.runs if run.text.strip()]
    try:
        alignment = paragraph.alignment.name.lower() if paragraph.alignment is not None else None
    except AttributeError:
        alignment = str(paragraph.alignment) if paragraph.alignment is not None else None
    style_name = style.name if style else "Normal"
    return {
        "kind": "paragraph", "text": text, "style_name": style_name,
        "bold": bool(direct_bold) and all(direct_bold),
        "italic": bool(direct_italic) and all(direct_italic),
        "font_size": max(sizes) if sizes else None, "alignment": alignment,
        "all_caps": bool(text) and any(c.isalpha() for c in text) and text.upper() == text,
        "centered": alignment == "center", "word_count": len(re.findall(r"\b\w+\b", text)),
        "position": position, "in_table": in_table,
        "numbered": bool(paragraph._p.pPr is not None and paragraph._p.pPr.numPr is not None),
    }


def read_document(path: str | Path) -> list[dict[str, Any]]:
    """Return ordered paragraph/table blocks and their formatting facts."""
    source = Path(path)
    if source.suffix.lower() != ".docx":
        raise ValueError("Please choose a .docx Word document.")
    try:
        document = Document(BytesIO(source.read_bytes()))
    except Exception as exc:
        raise ValueError("This file could not be opened as a Word document. It may be empty, damaged, or password-protected.") from exc
    blocks: list[dict[str, Any]] = []
    body = document.element.body
    for child in body.iterchildren():
        if isinstance(child, CT_P):
            para = Paragraph(child, document)
            blocks.append(_paragraph_facts(para, len(blocks)))
        elif isinstance(child, CT_Tbl):
            table = Table(child, document)
            rows = [[cell.text.strip() for cell in row.cells] for row in table.rows]
            text = "\n".join("\t".join(row) for row in rows)
            blocks.append({"kind": "table", "text": text, "rows": rows, "style_name": None,
                           "bold": False, "italic": False, "font_size": None, "alignment": None,
                           "all_caps": False, "centered": False,
                           "word_count": len(re.findall(r"\b\w+\b", text)), "position": len(blocks),
                           "in_table": True, "numbered": False})
    return blocks


read_docx = read_document
