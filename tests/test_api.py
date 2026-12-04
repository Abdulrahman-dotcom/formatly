from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor
from io import BytesIO
import logging
import os
from pathlib import Path
import time
from zipfile import ZipFile

from docx import Document
from fastapi.testclient import TestClient
import pytest

from app import main
from app.analysis.heading_detector import detect_structure
from app.config import settings
from app.jobs import cleanup_expired_jobs


ROOT = Path(__file__).resolve().parents[1]
SAMPLES = ROOT / "samples" / "messy"
SAMPLE_NAMES = [
    "sample-a-clean-heading-styles.docx",
    "sample-b-fake-headings-bold-only.docx",
    "sample-c-very-messy.docx",
    "sample-d-short-seminar-report.docx",
]
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"


@pytest.fixture
def client(tmp_path, monkeypatch):
    monkeypatch.setattr(settings, "storage_dir", tmp_path / "api-storage")
    monkeypatch.setattr(settings, "job_retention_hours", 24)
    monkeypatch.setattr(settings, "cleanup_interval_hours", 1)
    monkeypatch.setattr(settings, "max_upload_mb", 25)
    monkeypatch.setattr(settings, "max_concurrent_jobs", 2)
    monkeypatch.setattr(settings, "soffice_path", None)
    monkeypatch.delenv("SOFFICE_PATH", raising=False)
    with TestClient(main.app) as test_client:
        yield test_client


@pytest.fixture
def pdf_available():
    return main.find_soffice() is not None


def make_docx() -> bytes:
    document = Document()
    document.add_paragraph("A small project title", style="Title")
    document.add_paragraph("CHAPTER ONE: INTRODUCTION", style="Heading 1")
    document.add_paragraph("This is a body paragraph for the API tests.")
    stream = BytesIO()
    document.save(stream)
    return stream.getvalue()


def upload(client, content: bytes | None = None, *, filename="test.docx", content_type=DOCX_MIME, data=None):
    value = content if content is not None else make_docx()
    payload = {"toc_mode": "keep"}
    payload.update(data or {})
    return client.post("/api/jobs", files={"file": (filename, value, content_type)}, data=payload)


def text_tokens(document: Document) -> list[str]:
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    values = []
    for child in document.element.body.iterchildren():
        if child.tag.endswith("}p"):
            values.append(Paragraph(child, document).text)
        elif child.tag.endswith("}tbl"):
            values.extend(cell.text for row in Table(child, document).rows for cell in row.cells)
    return " ".join(values).split()


def test_health_templates_and_security_header(client):
    health = client.get("/api/health")
    assert health.status_code == 200
    assert health.json()["status"] == "ok"
    assert isinstance(health.json()["pdf_available"], bool)
    assert health.headers["x-content-type-options"] == "nosniff"
    templates = client.get("/api/templates")
    assert templates.status_code == 200
    assert any(item["id"] == "general-academic" for item in templates.json())


@pytest.mark.parametrize("sample_name", SAMPLE_NAMES)
def test_sample_upload_docx_report_and_download(client, sample_name):
    path = SAMPLES / sample_name
    if not path.is_file():
        pytest.skip(f"{sample_name} is not present")
    source_structure = detect_structure(path)
    response = upload(client, path.read_bytes(), filename=sample_name, data={"outputs": "docx"})
    assert response.status_code == 201, response.text
    job = response.json()
    assert job["status"] == "done"
    assert client.get(f"/api/jobs/{job['id']}").json() == job
    report = job["report"]
    assert len(report["chapters"]) == len(source_structure.chapters)
    assert report["chapter_count"] == len(source_structure.chapters)
    assert report["heading_counts"] == {
        f"level_{level}": sum(item.level == level for item in source_structure.headings)
        for level in (1, 2, 3)
    }
    downloaded = client.get(job["downloads"]["docx"])
    assert downloaded.status_code == 200
    assert downloaded.headers["content-type"].startswith(DOCX_MIME)
    output = Document(BytesIO(downloaded.content))
    assert text_tokens(Document(path)) == text_tokens(output)


def test_both_outputs_and_pdf_availability(client, pdf_available):
    response = upload(client, data={"outputs": "both"})
    if not pdf_available:
        assert response.status_code == 422
        assert response.json()["error"]["stage"] == "pdf"
        return
    assert response.status_code == 201
    job = response.json()
    assert "pdf" in job["downloads"]
    pdf = client.get(job["downloads"]["pdf"])
    assert pdf.status_code == 200 and pdf.content.startswith(b"%PDF")
    assert job["report"]["pdf_page_count"] >= 1


def test_pdf_failure_keeps_docx_available_for_both_outputs(client, monkeypatch):
    missing_soffice = str(Path(settings.storage_dir) / "missing-soffice.exe")
    monkeypatch.setattr(settings, "soffice_path", missing_soffice)
    monkeypatch.setenv("SOFFICE_PATH", missing_soffice)
    response = upload(client, data={"outputs": "both"})
    assert response.status_code == 201
    job = response.json()
    assert "docx" in job["downloads"]
    assert "pdf" not in job["downloads"]
    assert job["report"]["pdf_status"] == "failed"
    assert job["report"]["pdf_failure_reason"]
    assert any("PDF export" in warning or "LibreOffice" in warning
               for warning in job["report"]["warnings"])
    assert client.get(job["downloads"]["docx"]).status_code == 200


def test_validation_errors(client, monkeypatch):
    missing = client.post("/api/jobs", data={"template_id": "general-academic"})
    assert missing.status_code == 422 and missing.json()["error"]["code"] == "missing_file"

    wrong = upload(client, filename="notes.txt", content_type="text/plain")
    assert wrong.status_code == 415 and wrong.json()["error"]["code"] == "unsupported_file"
    wrong_extension = upload(client, filename="notes.txt", content_type=DOCX_MIME)
    assert wrong_extension.status_code == 415 and wrong_extension.json()["error"]["code"] == "unsupported_file"

    empty = upload(client, b"")
    assert empty.status_code == 400 and empty.json()["error"]["code"] == "empty_file"

    monkeypatch.setattr(settings, "max_upload_mb", 1)
    large = upload(client, b"x" * (1024 * 1024 + 1))
    assert large.status_code == 413 and large.json()["error"]["code"] == "file_too_large"
    monkeypatch.setattr(settings, "max_upload_mb", 25)

    non_zip = upload(client, b"not a zip")
    assert non_zip.status_code == 415 and non_zip.json()["error"]["code"] == "unsupported_file"

    missing_document_xml = BytesIO()
    with ZipFile(missing_document_xml, "w") as archive:
        archive.writestr("readme.txt", "not a Word document")
    not_docx = upload(client, missing_document_xml.getvalue())
    assert not_docx.status_code == 415 and not_docx.json()["error"]["code"] == "unsupported_file"

    missing_template = upload(client, data={"template_id": "does-not-exist"})
    assert missing_template.status_code == 404 and missing_template.json()["error"]["code"] == "unknown_template"

    bad_output = upload(client, data={"outputs": "word"})
    assert bad_output.status_code == 422 and bad_output.json()["error"]["code"] == "unknown_outputs"
    bad_toc_mode = upload(client, data={"toc_mode": "ignore"})
    assert bad_toc_mode.status_code == 422
    assert bad_toc_mode.json()["error"]["code"] == "validation_error"

    corrupted = BytesIO()
    with ZipFile(corrupted, "w") as archive:
        archive.writestr("word/document.xml", "not valid document XML")
    invalid_docx = upload(client, corrupted.getvalue())
    assert invalid_docx.status_code == 422 and invalid_docx.json()["error"]["code"] == "invalid_docx"
    assert "could not be opened" in invalid_docx.json()["error"]["message"]


def test_corrupt_processing_error_has_safe_stage_reference_and_redacted_log(client, caplog):
    secret = "StudentPrivateContentXYZ"
    source = BytesIO(make_docx())
    broken = BytesIO()
    with ZipFile(source) as original, ZipFile(broken, "w") as changed:
        for item in original.infolist():
            data = original.read(item.filename)
            if item.filename == "word/document.xml":
                data = f"<root><w:t>{secret}".encode("utf-8")
            changed.writestr(item, data)

    with caplog.at_level(logging.ERROR, logger="formatly.api"):
        response = upload(client, broken.getvalue())
    assert response.status_code == 422
    error = response.json()["error"]
    assert error["stage"] == "read"
    assert len(error["reference"]) == 32
    assert "could not be opened" in error["message"]
    assert "stage=read" in caplog.text and "exception_class=ValueError" in caplog.text
    assert error["reference"] in caplog.text
    assert secret not in caplog.text


def test_processing_failed_response_includes_stage_reference_and_private_log(
        client, monkeypatch, caplog):
    private_text = "StudentPrivateContentForFailureXYZ"
    cover_detail = "PrivateSupervisorDetailForFailureXYZ"
    private_filename = "student-private-upload.docx"
    source = Document()
    source.add_paragraph("CHAPTER ONE: INTRODUCTION", style="Heading 1")
    source.add_paragraph(private_text)
    stream = BytesIO()
    source.save(stream)

    def fail_at_sections(*args, stage_callback=None, **kwargs):
        stage_callback("sections")
        raise RuntimeError(f"{private_text} {cover_detail}")

    monkeypatch.setattr("app.pipeline.format_document", fail_at_sections)
    with caplog.at_level(logging.ERROR, logger="formatly.pipeline"):
        response = upload(client, stream.getvalue(), filename=private_filename,
                          data={"outputs": "docx", "cover_mode": "generate",
                                "supervisor": cover_detail})

    assert response.status_code == 422
    error = response.json()["error"]
    assert error["stage"] == "sections"
    assert len(error["reference"]) == 32
    assert "could not format" in error["message"]
    assert error["reference"] in caplog.text
    assert "stage=sections" in caplog.text
    assert "exception_class=RuntimeError" in caplog.text
    assert private_text not in caplog.text
    assert cover_detail not in caplog.text
    assert private_filename not in caplog.text


def test_opt_in_cover_generation_and_detail_length_validation(client):
    response = upload(client, data={
        "outputs": "docx", "cover_mode": "generate", "author": "Sample Student",
        "department": "Computing", "institution": "Example University",
        "degree": "BSc", "month_year": "November 2026",
    })
    assert response.status_code == 201, response.text
    report = response.json()["report"]
    assert report["cover_generated"] is True
    assert report["replaced_cover_lines"] == ["A small project title"]

    invalid = upload(client, data={"cover_mode": "generate", "title": "x" * 301})
    assert invalid.status_code == 422
    assert invalid.json()["error"]["code"] == "validation_error"


def test_toc_generation_is_the_api_default(client):
    response = client.post("/api/jobs", files={
        "file": ("test.docx", make_docx(), DOCX_MIME),
    }, data={"outputs": "docx"})
    assert response.status_code == 201, response.text
    report = response.json()["report"]
    assert report["toc_generated"] is True
    assert report["toc_entries"] >= 1
    assert report["toc_page_numbers"] in {"computed", "pending-in-word", "off"}


def test_path_traversal_filename_stays_in_job_folder(client):
    response = upload(client, filename="../../x.docx", data={"outputs": "docx"})
    assert response.status_code == 201
    job = response.json()
    folder = Path(settings.jobs_dir) / job["id"]
    assert folder.resolve().parent == Path(settings.jobs_dir).resolve()
    result = client.get(job["downloads"]["docx"])
    assert result.status_code == 200
    assert "x-formatted.docx" in result.headers["content-disposition"]
    missing_pdf = client.get(f"/api/jobs/{job['id']}/download/pdf")
    assert missing_pdf.status_code == 404 and missing_pdf.json()["error"]["code"] == "output_not_found"


def test_get_expired_job_cleanup_and_delete(client, monkeypatch):
    response = upload(client)
    job_id = response.json()["id"]
    folder = Path(settings.jobs_dir) / job_id
    old = time.time() - 7200
    os.utime(folder, (old, old))
    monkeypatch.setattr(settings, "job_retention_hours", 1)
    assert client.get(f"/api/jobs/{job_id}").status_code == 404

    monkeypatch.setattr(settings, "job_retention_hours", 0)
    stale = Path(settings.jobs_dir) / ("a" * 32)
    stale.mkdir()
    profile = Path(settings.storage_dir) / ".lo-profile"
    profile.mkdir(parents=True, exist_ok=True)
    profile_file = profile / "keep.txt"
    profile_file.write_text("persistent profile", encoding="utf-8")
    cleanup_expired_jobs()
    assert not stale.exists()
    assert profile_file.exists()

    monkeypatch.setattr(settings, "job_retention_hours", 24)
    fresh_response = upload(client)
    fresh_id = fresh_response.json()["id"]
    assert client.delete(f"/api/jobs/{fresh_id}").status_code == 204
    assert not (Path(settings.jobs_dir) / fresh_id).exists()
    second = client.delete(f"/api/jobs/{fresh_id}")
    assert second.status_code == 404 and second.json()["error"]["code"] == "job_not_found"


def test_two_uploads_at_once_succeed(client):
    def submit(_):
        return client.post("/api/jobs", files={"file": ("parallel.docx", make_docx(), DOCX_MIME)},
                           data={"outputs": "docx"})

    with ThreadPoolExecutor(max_workers=2) as executor:
        responses = list(executor.map(submit, range(2)))
    assert [response.status_code for response in responses] == [201, 201]
