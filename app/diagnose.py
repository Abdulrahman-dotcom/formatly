"""Run isolated DOCX diagnostic stages and report unusual Word content."""
from __future__ import annotations

import argparse
from collections import Counter
from contextlib import contextmanager
from functools import lru_cache
from pathlib import Path
import re
import sys
import tempfile
import time
import traceback
from typing import Callable, TextIO
from zipfile import BadZipFile, ZipFile
import xml.etree.ElementTree as ET

from docx import Document
from docx.oxml.ns import qn

from app.analysis.heading_detector import detect_structure
from app.errors import FormatError
from app.formatting.engine import format_document
from app.formatting.front_matter import build_front_matter
from app.formatting.sections import apply_document_sections
from app.export.pdf_export import export_pdf, find_soffice, inspect_pdf_quality
from app.config import settings
from app.template_loader import load_template


STAGES = ("read", "detect", "format", "front_matter", "sections", "pdf")


@lru_cache(maxsize=1)
def _builtin_style_ids() -> frozenset[str]:
    return frozenset(style.style_id for style in Document().styles if style.builtin)


@contextmanager
def _temporary_storage(path: Path):
    previous = settings.storage_dir
    settings.storage_dir = path
    try:
        yield
    finally:
        settings.storage_dir = previous


def inspect_unusual_content(path: str | Path) -> dict[str, int]:
    """Count notable Word constructs from package XML without printing text."""
    counts = Counter()
    defined_style_ids: set[str] = set()
    names = {"images": ("drawing", "pict"), "tables": ("tbl",),
             "text_boxes": ("txbxContent",), "content_controls": ("sdt",),
             "tracked_changes": ("ins", "del", "moveTo", "moveFrom"),
             "equations": ("oMath", "oMathPara"), "footnotes": ("footnoteReference",)}
    try:
        with ZipFile(path) as archive:
            try:
                styles_root = ET.fromstring(archive.read("word/styles.xml"))
                defined_style_ids = {
                    style.get(qn("w:styleId"))
                    for style in styles_root.findall(qn("w:style"))
                    if style.get(qn("w:styleId"))
                }
            except (KeyError, ET.ParseError):
                pass
            for name in archive.namelist():
                if not (name.startswith("word/") and name.endswith(".xml")):
                    continue
                try:
                    root = ET.fromstring(archive.read(name))
                except ET.ParseError:
                    continue
                for element in root.iter():
                    tag = element.tag.rsplit("}", 1)[-1]
                    for label, tags in names.items():
                        if tag in tags:
                            counts[label] += 1
                    if name == "word/comments.xml" and tag == "comment":
                        counts["comments"] += 1
                    elif tag in {"commentRangeStart", "commentReference"}:
                        counts["comment_references"] += 1
                    if tag == "fldSimple" or (tag == "fldChar"
                                               and element.get(qn("w:fldCharType")) == "begin"):
                        counts["fields"] += 1
                    if tag == "sectPr" and name == "word/document.xml":
                        # Count explicit section breaks attached to paragraphs,
                        # excluding the document-level final section properties.
                        counts["existing_section_breaks"] += 1
                if name == "word/document.xml":
                    body = root.find(f".//{qn('w:body')}")
                    if body is not None:
                        final = body.find(qn("w:sectPr"))
                        if final is not None and counts["existing_section_breaks"]:
                            counts["existing_section_breaks"] -= 1
    except (OSError, BadZipFile):
        pass
    if not counts["comments"]:
        counts["comments"] = counts["comment_references"]
    counts["missing_builtin_styles"] = len(_builtin_style_ids() - defined_style_ids)
    return {name: int(counts[name]) for name in (
        "images", "tables", "text_boxes", "content_controls", "comments",
        "tracked_changes", "fields", "existing_section_breaks", "equations", "footnotes",
        "missing_builtin_styles",
    )}


def _section_stage(path: Path, template_id: str, structure) -> int:
    from app.formatting.engine import _body_children

    document = Document(str(path))
    paragraphs = {position: value for position, kind, value in _body_children(document)
                  if kind == "paragraph"}
    warnings = []
    result = apply_document_sections(document, structure, load_template(template_id),
                                     paragraphs, warnings)
    return result.sections_created


def _is_heading_style(style_name: str) -> bool:
    folded = style_name.casefold()
    return folded.startswith("heading ") or folded == "formatly front heading"


def _document_quality(path: Path, structure, pdf_quality: dict | None,
                      original_page_count: int | None,
                      original_pdf_error: str | None) -> dict:
    document = Document(str(path)) if path.is_file() else None
    paragraphs = document.paragraphs if document is not None else []
    counts = Counter()
    empty_headings = 0
    page_number_headings = 0
    for paragraph in paragraphs:
        style_name = paragraph.style.name
        if not _is_heading_style(style_name):
            continue
        match = re.search(r"(\d+)$", style_name)
        level = min(int(match.group(1)), 3) if match else 1
        counts[level] += 1
        if not paragraph.text.strip():
            empty_headings += 1
        if re.search(r"(?:\d{1,3}|[.\t ]+[ivxlcdm]+)$",
                     paragraph.text.strip(), re.I):
            page_number_headings += 1

    cover_heading_count = 0
    if structure is not None and document is not None:
        first_front = min((item.position for item in structure.front_matter), default=None)
        cover_blocks = [block for block in structure.blocks
                        if block.kind == "paragraph" and block.text.strip()
                        and first_front is not None and block.position < first_front]
        cursor = 0
        for block in cover_blocks:
            for index in range(cursor, len(paragraphs)):
                if paragraphs[index].text.strip() != block.text.strip():
                    continue
                if _is_heading_style(paragraphs[index].style.name):
                    cover_heading_count += 1
                cursor = index + 1
                break

    sections = []
    if document is not None:
        for index, section in enumerate(document.sections, 1):
            page_number = section._sectPr.find(qn("w:pgNumType"))
            page_field = any(
                "PAGE" in (instruction.text or "").upper()
                for story in (section.header, section.footer)
                for instruction in story._element.xpath(".//w:instrText")
            )
            sections.append({
                "index": index,
                "format": page_number.get(qn("w:fmt")) if page_number is not None else "default",
                "start": page_number.get(qn("w:start")) if page_number is not None else "default",
                "has_page_field": page_field,
            })

    return {
        "pages_before": original_page_count,
        "pages_after": pdf_quality["page_count"] if pdf_quality else None,
        "blank_pages": pdf_quality["blank_page_count"] if pdf_quality else None,
        "heading_counts": {f"level_{level}": counts[level] for level in (1, 2, 3)},
        "empty_headings": empty_headings,
        "headings_ending_in_page_number": page_number_headings,
        "cover_lines_as_headings": cover_heading_count,
        "sections": sections,
        "original_pdf_error": original_pdf_error,
    }


def diagnose_document(path: str | Path, template_id: str = "general-academic", *,
                      stage_functions: dict[str, Callable[[], object]] | None = None,
                      output: TextIO | None = None) -> dict:
    """Run stages independently; optional callables make stage failures testable."""
    source = Path(path)
    stream = output or sys.stdout
    overrides = stage_functions or {}
    summary: dict[str, dict[str, object]] = {
        stage: {"status": "not_run", "seconds": 0.0} for stage in STAGES
    }
    results: dict[str, object] = {}
    temporary: tempfile.TemporaryDirectory | None = None
    format_substage = {"name": "format"}

    def run(stage: str, function: Callable[[], object]):
        started = time.perf_counter()
        try:
            result = overrides[stage]() if stage in overrides else function()
            results[stage] = result
            summary[stage]["status"] = "OK"
            return result
        except Exception as exc:
            internal = (exc.stage if isinstance(exc, FormatError)
                        else format_substage["name"] if stage == "format" else None)
            suffix = f" at {internal}" if internal and internal != "format" else ""
            root_exception = exc
            while isinstance(root_exception, FormatError) and root_exception.__cause__ is not None:
                root_exception = root_exception.__cause__
            summary[stage]["status"] = f"FAILED ({type(root_exception).__name__}{suffix})"
            summary[stage]["exception"] = (
                f"{type(root_exception).__name__}: {root_exception}"
            )
            if internal and internal != "format":
                summary[stage]["failed_substage"] = internal
            print(f"\n{stage} failed{suffix}: "
                  f"{type(root_exception).__name__}: {root_exception}", file=stream)
            print("".join(traceback.format_exception(type(exc), exc, exc.__traceback__)),
                  file=stream, end="")
            return None
        finally:
            summary[stage]["seconds"] = round(time.perf_counter() - started, 3)

    read_result = run("read", lambda: Document(str(source)))
    structure = run("detect", lambda: detect_structure(source))
    temporary = tempfile.TemporaryDirectory(prefix="formatly-diagnose-")
    temp_path = Path(temporary.name)
    def format_stage():
        return format_document(
            source, template_id, temp_path / "diagnostic-formatted.docx",
            cover_mode="keep", toc_mode="generate",
            stage_callback=lambda name: format_substage.update(name=name),
        )

    with _temporary_storage(temp_path / "storage"):
        formatted = run("format", format_stage)

    if structure is None:
        summary["front_matter"]["status"] = "SKIPPED (structure unavailable)"
        summary["sections"]["status"] = "SKIPPED (structure unavailable)"
    else:
        def front_stage():
            document = Document(str(source))
            return build_front_matter(document, load_template(template_id), None, structure)

        run("front_matter", front_stage)
        run("sections", lambda: _section_stage(source, template_id, structure))

    if formatted is None or not find_soffice():
        summary["pdf"]["status"] = ("SKIPPED (formatted output unavailable)" if formatted is None
                                      else "SKIPPED (LibreOffice unavailable)")
    else:
        def pdf_stage():
            formatted_export = export_pdf(
                formatted.output_path, temp_path / "pdf-formatted",
            )
            original_export = None
            original_error = None
            try:
                original_export = export_pdf(source, temp_path / "pdf-original")
            except Exception as exc:
                original_error = f"{type(exc).__name__}: {exc}"
            return {
                "formatted_quality": inspect_pdf_quality(formatted_export.pdf_path),
                "original_page_count": (
                    original_export.page_count if original_export is not None else None
                ),
                "original_error": original_error,
            }

        with _temporary_storage(temp_path / "storage"):
            run("pdf", pdf_stage)

    pdf_result = results.get("pdf")
    quality = _document_quality(
        formatted.output_path if formatted is not None else Path(),
        structure,
        pdf_result.get("formatted_quality") if isinstance(pdf_result, dict) else None,
        pdf_result.get("original_page_count") if isinstance(pdf_result, dict) else None,
        pdf_result.get("original_error") if isinstance(pdf_result, dict) else None,
    )

    print("Stage summary:", file=stream)
    for stage in STAGES:
        item = summary[stage]
        print(f"{stage}: {item['status']} ({item['seconds']:.3f}s)", file=stream)

    print("Detected structure:", file=stream)
    if structure is None:
        print("unavailable", file=stream)
    else:
        first_front = min(structure.front_matter, key=lambda item: item.position, default=None)
        first_chapter = min(structure.chapters, key=lambda item: item.position, default=None)
        print(f"title: {structure.title or 'Not detected'}", file=stream)
        print("cover lines:", file=stream)
        if structure.cover_page_lines:
            for line in structure.cover_page_lines:
                print(f"- {line}", file=stream)
        else:
            print("- none", file=stream)
        print(f"first front matter heading: {first_front.title if first_front else 'Not detected'}",
              file=stream)
        print(f"first chapter heading: {first_chapter.text if first_chapter else 'Not detected'}",
              file=stream)

    print("Quality:", file=stream)
    print(f"pages before: {quality['pages_before'] if quality['pages_before'] is not None else 'Unavailable'}",
          file=stream)
    print(f"pages after: {quality['pages_after'] if quality['pages_after'] is not None else 'Unavailable'}",
          file=stream)
    print(f"blank pages: {quality['blank_pages'] if quality['blank_pages'] is not None else 'Unavailable'}",
          file=stream)
    print("headings by level: " + ", ".join(
        f"L{level}={quality['heading_counts'][f'level_{level}']}" for level in (1, 2, 3)
    ), file=stream)
    print(f"empty headings: {quality['empty_headings']}", file=stream)
    print(f"headings ending in a page number: {quality['headings_ending_in_page_number']}",
          file=stream)
    print(f"cover lines that became headings: {quality['cover_lines_as_headings']}",
          file=stream)
    print("sections:", file=stream)
    if quality["sections"]:
        for section in quality["sections"]:
            print(f"- {section['index']}: format={section['format']}, start={section['start']}, "
                  f"page_field={section['has_page_field']}", file=stream)
    else:
        print("- unavailable", file=stream)
    if quality["original_pdf_error"]:
        print(f"original PDF error: {quality['original_pdf_error']}", file=stream)

    inventory = inspect_unusual_content(source)
    print("Unusual content counts:", file=stream)
    for name, count in inventory.items():
        print(f"{name}: {count}", file=stream)
    if temporary is not None:
        temporary.cleanup()
    return {"summary": summary, "unusual_content": inventory, "quality": quality, "results": results,
            "read_succeeded": read_result is not None}


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Diagnose a Word document by processing stage")
    parser.add_argument("document", type=Path, help="path to a .docx file")
    parser.add_argument("--template", default="general-academic")
    args = parser.parse_args(argv)
    diagnose_document(args.document, args.template)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
