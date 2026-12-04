"""DOCX layout and visual-release checks that do not rewrite the document."""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn


@dataclass(frozen=True)
class LayoutResult:
    passed: bool
    critical_failures: tuple[str, ...]
    warnings: tuple[str, ...]
    heading_count: int
    orphan_heading_count: int
    table_row_count: int
    unsplittable_row_count: int
    image_caption_group_count: int


def verify_layout(path: str | Path) -> LayoutResult:
    source = Path(path)
    critical: list[str] = []
    warnings: list[str] = []
    try:
        document = Document(str(source))
    except Exception:
        return LayoutResult(
            False, ("Layout verification could not open the formatted DOCX.",),
            (), 0, 0, 0, 0, 0,
        )

    paragraphs = list(document.paragraphs)
    heading_count = sum(
        bool(paragraph.style and paragraph.style.name.startswith("Heading"))
        for paragraph in paragraphs
    )
    orphan_headings = []
    for index, paragraph in enumerate(paragraphs):
        if paragraph.style and paragraph.style.name.startswith("Heading"):
            following = sum(
                bool(value.text.strip())
                for value in paragraphs[index + 1:index + 3]
            )
            if following == 0:
                orphan_headings.append(paragraph.text[:80])
    if orphan_headings:
        warnings.append(
            f"{len(orphan_headings)} heading(s) may be stranded at the end of a page."
        )

    table_row_count = 0
    unsplittable_rows = 0
    for table in document.tables:
        for row in table.rows:
            table_row_count += 1
            tr_pr = row._tr.trPr
            cant_split = tr_pr is not None and tr_pr.find(qn("w:cantSplit")) is not None
            if not cant_split:
                unsplittable_rows += 1

    image_caption_groups = 0
    for index, paragraph in enumerate(paragraphs):
        if paragraph._p.xpath(".//w:drawing"):
            following = paragraphs[index + 1:index + 3]
            if any(text.text.strip().casefold().startswith(("figure ", "table "))
                   for text in following):
                image_caption_groups += 1

    if not source.is_file():
        critical.append("Formatted DOCX is missing for layout verification.")

    return LayoutResult(
        passed=not critical,
        critical_failures=tuple(critical),
        warnings=tuple(warnings),
        heading_count=heading_count,
        orphan_heading_count=len(orphan_headings),
        table_row_count=table_row_count,
        unsplittable_row_count=unsplittable_rows,
        image_caption_group_count=image_caption_groups,
    )
