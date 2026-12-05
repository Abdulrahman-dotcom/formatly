from __future__ import annotations

from pathlib import Path
import re
from zipfile import ZipFile
import xml.etree.ElementTree as ET

import pytest
from docx import Document
from docx.oxml.ns import qn
from pypdf import PdfReader

from app.config import settings
from app.export.pdf_export import pdf_drawn_image_count
from app.pipeline import run_job


ROOT = Path(__file__).resolve().parents[1]
BENCHMARK = ROOT / "samples" / "messy" / "Olanrewaju Fatiah report_072924.docx"


def _package_parts(path: Path, prefix: str) -> dict[str, bytes]:
    with ZipFile(path) as archive:
        return {
            name: archive.read(name)
            for name in archive.namelist()
            if name.startswith(prefix) and not name.endswith("/")
        }


def _normalized_alphanumeric(text: str) -> str:
    return re.sub(r"[^a-z0-9]", "", text.casefold())


@pytest.mark.skipif(not BENCHMARK.is_file(), reason="real-world benchmark DOCX is not present")
def test_real_world_quality_pipeline_acceptance(tmp_path, monkeypatch):
    monkeypatch.setattr(settings, "quality_compare_original_pdf", True)
    monkeypatch.setattr(settings, "job_time_budget_seconds", 600)
    source = tmp_path / "benchmark.docx"
    source.write_bytes(BENCHMARK.read_bytes())
    source_paragraphs = [
        paragraph.text for paragraph in Document(source).paragraphs
        if paragraph.text.strip()
    ]

    result = run_job(source, "general-academic", ["docx", "pdf"], toc_mode="keep")

    assert result.formatted_docx.is_file()
    assert result.pdf_path is not None and result.pdf_path.is_file()
    report = result.report
    assert report["chapter_count"] == 5
    assert [chapter.split(":", 1)[0].strip().casefold()
            for chapter in report["chapters"]] == [
        "chapter 1", "chapter 2", "chapter 3", "chapter 4", "chapter 5",
    ]
    formatted = Document(result.formatted_docx)
    assert source_paragraphs == [
        paragraph.text for paragraph in formatted.paragraphs if paragraph.text.strip()
    ]

    heading_paragraphs = [
        paragraph for paragraph in formatted.paragraphs
        if paragraph.style.name.casefold().startswith("heading ")
        or paragraph.style.name.casefold() == "formatly front heading"
    ]
    assert not [paragraph for paragraph in heading_paragraphs if not paragraph.text.strip()]
    assert not [
        paragraph for paragraph in heading_paragraphs
        if re.search(r"(?:\d{1,3}|[.\t ]+[ivxlcdm]+)$", paragraph.text.strip(), re.I)
    ]
    certification_index = next(
        index for index, paragraph in enumerate(formatted.paragraphs)
        if paragraph.text.strip().casefold() == "certification"
    )
    assert not any(
        paragraph.style.name.casefold().startswith("heading ")
        or paragraph.style.name.casefold() == "formatly front heading"
        for paragraph in formatted.paragraphs[:certification_index]
    )
    for front_heading in ("CERTIFICATION", "DEDICATION", "ACKNOWLEDGEMENT"):
        paragraph = next(p for p in formatted.paragraphs
                         if p.text.strip().casefold() == front_heading.casefold())
        assert paragraph.style.name in {"Heading 1", "Formatly Front Heading"}

    sections = formatted.sections
    assert len(sections) == 3
    expected_formats = ("lowerRoman", "lowerRoman", "decimal")
    expected_fields = (False, True, True)
    for section, expected_format, expected_field in zip(
            sections, expected_formats, expected_fields):
        page_number = section._sectPr.find(qn("w:pgNumType"))
        assert page_number.get(qn("w:fmt")) == expected_format
        assert page_number.get(qn("w:start")) == "1"
        has_page_field = any(
            "PAGE" in (instruction.text or "").upper()
            for story in (section.header, section.footer)
            for instruction in story._element.xpath(".//w:instrText")
        )
        assert has_page_field is expected_field

    pdf_pages = PdfReader(str(result.pdf_path)).pages
    page_texts = [(page.extract_text() or "").strip() for page in pdf_pages]
    title = report["title"]
    title_page = next(index for index, text in enumerate(page_texts) if title in text)
    front_page = next(index for index, text in enumerate(page_texts)
                      if "CERTIFICATION" in text.upper())
    body_page = next(index for index, text in enumerate(page_texts)
                     if "CHAPTER 1: INTRODUCTION" in text.upper())
    assert title_page == 0
    assert 1 <= front_page <= 2
    assert "i" in re.findall(r"\b[\w]+\b", page_texts[front_page].casefold())
    body_tokens = re.findall(r"\b[\w]+\b", page_texts[body_page].casefold())
    assert body_tokens[:3] == ["1", "chapter", "1"]
    assert report["blank_page_count"] == 0
    assert report["original_page_count"] is not None
    assert report["formatted_page_count"] <= report["original_page_count"] * 1.1
    assert result.report["formatted_page_count"] == result.pdf_page_count

    original_media = _package_parts(source, "word/media/")
    formatted_media = _package_parts(result.formatted_docx, "word/media/")
    assert len(original_media) == 9
    assert formatted_media == original_media
    original_diagrams = _package_parts(source, "word/diagrams/")
    formatted_diagrams = _package_parts(result.formatted_docx, "word/diagrams/")
    assert formatted_diagrams == original_diagrams
    assert pdf_drawn_image_count(result.pdf_path) >= len(original_media)

    with ZipFile(source) as archive:
        diagram_data = ET.fromstring(archive.read("word/diagrams/data1.xml"))
    smartart_labels = [
        element.text or "" for element in diagram_data.iter()
        if element.tag.rsplit("}", 1)[-1] == "t" and (element.text or "").strip()
    ]
    visible_pdf_text = _normalized_alphanumeric(" ".join(page_texts))
    assert smartart_labels
    assert all(_normalized_alphanumeric(label) in visible_pdf_text
               for label in smartart_labels)
