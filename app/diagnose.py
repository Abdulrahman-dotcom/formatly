"""Run isolated DOCX diagnostic stages and report unusual Word content."""
from __future__ import annotations

import argparse
from collections import Counter
from contextlib import contextmanager
from functools import lru_cache
from pathlib import Path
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
from app.export.pdf_export import export_pdf, find_soffice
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
        with _temporary_storage(temp_path / "storage"):
            run("pdf", lambda: export_pdf(formatted.output_path, temp_path / "pdf"))

    print("Stage summary:", file=stream)
    for stage in STAGES:
        item = summary[stage]
        print(f"{stage}: {item['status']} ({item['seconds']:.3f}s)", file=stream)

    inventory = inspect_unusual_content(source)
    print("Unusual content counts:", file=stream)
    for name, count in inventory.items():
        print(f"{name}: {count}", file=stream)
    if temporary is not None:
        temporary.cleanup()
    return {"summary": summary, "unusual_content": inventory, "results": results,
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
