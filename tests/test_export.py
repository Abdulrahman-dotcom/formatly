from __future__ import annotations

from pathlib import Path
import subprocess

import pytest

from app.export import docx_export, pdf_export


def test_docx_export_sanitizes_name_and_copies(tmp_path):
    source = tmp_path / "work.docx"
    source.write_bytes(b"word")
    output = docx_export.export_docx(source, tmp_path / "job", "../../bad:name.docx")
    assert output.name == "bad_name-formatted.docx"
    assert output.read_bytes() == b"word"
    assert output.parent.name == "job"


def test_safe_display_name_strips_controls_and_limits_length():
    result = docx_export.safe_display_name("C:\\Users\\me\\" + "x" * 200 + "\n.docx")
    assert "\\" not in result and "/" not in result and "\n" not in result
    assert len(result) <= 120


def test_pdf_export_uses_fake_soffice_and_returns_page_count(tmp_path, monkeypatch):
    source = tmp_path / "formatted.docx"
    source.write_bytes(b"docx")
    monkeypatch.setattr(pdf_export, "find_soffice", lambda: "fake-soffice")

    def fake_run(args, **kwargs):
        assert isinstance(args, list)
        assert "--headless" in args and "--norestore" in args
        assert any(arg.startswith("-env:UserInstallation=file:///") for arg in args)
        (tmp_path / "formatted.pdf").write_bytes(b"%PDF /Type /Page /Type /Pages /Type /Page ")
        return subprocess.CompletedProcess(args, 0, b"", b"")

    monkeypatch.setattr(pdf_export.subprocess, "run", fake_run)
    output, pages = pdf_export.export_pdf(source, tmp_path, timeout_seconds=3)
    assert output.name == "formatted.pdf"
    assert pages == 2
    assert not list(tmp_path.glob("formatly-lo-profile-*"))


def test_pdf_export_missing_converter_is_friendly(tmp_path, monkeypatch):
    monkeypatch.setattr(pdf_export, "find_soffice", lambda: None)
    with pytest.raises(pdf_export.PdfExportError, match="Word output is still available"):
        pdf_export.export_pdf(tmp_path / "input.docx", tmp_path)


def test_pdf_export_timeout_is_friendly_and_cleans_profile(tmp_path, monkeypatch):
    source = tmp_path / "input.docx"
    source.write_bytes(b"docx")
    monkeypatch.setattr(pdf_export, "find_soffice", lambda: "fake-soffice")

    def timeout(*args, **kwargs):
        raise subprocess.TimeoutExpired(args[0], kwargs["timeout"])

    monkeypatch.setattr(pdf_export.subprocess, "run", timeout)
    with pytest.raises(pdf_export.PdfExportError, match="timed out"):
        pdf_export.export_pdf(source, tmp_path, timeout_seconds=1)
    assert not list(tmp_path.glob("formatly-lo-profile-*"))


@pytest.mark.parametrize("returncode,write_file", [(1, False), (0, False)])
def test_pdf_export_failure_or_missing_output_is_friendly(tmp_path, monkeypatch, returncode, write_file):
    source = tmp_path / "input.docx"
    source.write_bytes(b"docx")
    monkeypatch.setattr(pdf_export, "find_soffice", lambda: "fake-soffice")

    def fake_run(args, **kwargs):
        if write_file:
            (tmp_path / "input.pdf").write_bytes(b"%PDF /Type /Page")
        return subprocess.CompletedProcess(args, returncode, b"", b"failed")

    monkeypatch.setattr(pdf_export.subprocess, "run", fake_run)
    with pytest.raises(pdf_export.PdfExportError):
        pdf_export.export_pdf(source, tmp_path, timeout_seconds=2)
