from __future__ import annotations

from pathlib import Path
import shutil
import subprocess
from concurrent.futures import ThreadPoolExecutor
import threading
import time

import pytest
from pypdf import PdfWriter
from pypdf.generic import (
    DecodedStreamObject, DictionaryObject, NameObject, NumberObject,
)

from app.config import settings
from app.export import docx_export, pdf_export


@pytest.fixture(autouse=True)
def use_temporary_pdf_storage(tmp_path, monkeypatch):
    monkeypatch.setattr(settings, "storage_dir", tmp_path / "profile storage")
    monkeypatch.setattr(settings, "pdf_conversion_retries", 1)
    monkeypatch.setattr(settings, "lo_profile_cleanup_retries", 3)
    monkeypatch.setattr(settings, "lo_profile_cleanup_delay_seconds", 0)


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
    profile_args = []

    def fake_run(args, **kwargs):
        assert isinstance(args, list)
        assert "--headless" in args and "--norestore" in args
        profile_arg = next(arg for arg in args if arg.startswith("-env:UserInstallation=file:///"))
        profile_args.append(profile_arg)
        expected_uri = (settings.storage_dir / ".lo-profile").resolve().as_uri()
        assert profile_arg == f"-env:UserInstallation={expected_uri}"
        output_dir = Path(args[args.index("--outdir") + 1])
        (output_dir / "formatted.pdf").write_bytes(b"%PDF /Type /Page /Type /Pages /Type /Page ")
        return subprocess.CompletedProcess(args, 0, b"", b"")

    monkeypatch.setattr(pdf_export.subprocess, "run", fake_run)
    result = pdf_export.export_pdf(source, tmp_path, timeout_seconds=3)
    output, pages = result
    assert output.name == "formatted.pdf"
    assert pages == 2
    assert result.diagnostics.return_code == 0
    assert result.diagnostics.output_exists and result.diagnostics.output_size_bytes > 0
    assert result.diagnostics.command_line.endswith("<input.docx>")
    assert str(source) not in result.diagnostics.command_line
    assert (settings.storage_dir / ".lo-profile").is_dir()
    second = pdf_export.export_pdf(source, tmp_path / "second-job", timeout_seconds=3)
    assert second.pdf_path.is_file()
    assert profile_args[0] == profile_args[1]


def test_pdf_export_missing_converter_is_friendly(tmp_path, monkeypatch):
    monkeypatch.setattr(pdf_export, "find_soffice", lambda: None)
    with pytest.raises(pdf_export.PdfExportError, match="Word output is still available"):
        pdf_export.export_pdf(tmp_path / "input.docx", tmp_path)


def test_pdf_quality_ignores_page_numbers_and_unused_images(tmp_path):
    path = tmp_path / "quality.pdf"
    writer = PdfWriter()
    font = DictionaryObject({
        NameObject("/Type"): NameObject("/Font"),
        NameObject("/Subtype"): NameObject("/Type1"),
        NameObject("/BaseFont"): NameObject("/Helvetica"),
    })
    font_reference = writer._add_object(font)
    image = DecodedStreamObject()
    image.set_data(b"\xff\x00\x00")
    image.update({
        NameObject("/Type"): NameObject("/XObject"),
        NameObject("/Subtype"): NameObject("/Image"),
        NameObject("/Width"): NumberObject(1),
        NameObject("/Height"): NumberObject(1),
        NameObject("/ColorSpace"): NameObject("/DeviceRGB"),
        NameObject("/BitsPerComponent"): NumberObject(8),
    })
    image_reference = writer._add_object(image)

    def add_page(content: bytes, *, image_resource: bool = False):
        page = writer.add_blank_page(width=100, height=100)
        resources = DictionaryObject({
            NameObject("/Font"): DictionaryObject({
                NameObject("/F1"): font_reference,
            }),
        })
        if image_resource:
            resources[NameObject("/XObject")] = DictionaryObject({
                NameObject("/Im0"): image_reference,
            })
        page[NameObject("/Resources")] = resources
        stream = DecodedStreamObject()
        stream.set_data(content)
        page[NameObject("/Contents")] = writer._add_object(stream)

    add_page(b"")
    add_page(b"BT /F1 12 Tf 10 50 Td (2) Tj ET")
    add_page(b"BT /F1 12 Tf 10 50 Td (Visible text) Tj ET")
    add_page(b"q 1 0 0 1 10 10 cm /Im0 Do Q", image_resource=True)
    add_page(b"", image_resource=True)
    with path.open("wb") as stream:
        writer.write(stream)

    assert pdf_export.inspect_pdf_quality(path) == {
        "page_count": 5,
        "blank_page_count": 3,
    }
    assert pdf_export.pdf_drawn_image_count(path) == 1


def test_pdf_export_timeout_is_friendly_and_cleans_profile(tmp_path, monkeypatch):
    source = tmp_path / "input.docx"
    source.write_bytes(b"docx")
    monkeypatch.setattr(pdf_export, "find_soffice", lambda: "fake-soffice")

    stdout = "\n".join(f"out-{index}" for index in range(25)).encode()
    stderr = "\n".join(f"err-{index}" for index in range(24)).encode()

    def timeout(*args, **kwargs):
        raise subprocess.TimeoutExpired(args[0], kwargs["timeout"], output=stdout, stderr=stderr)

    monkeypatch.setattr(pdf_export.subprocess, "run", timeout)
    with pytest.raises(pdf_export.PdfExportError, match="timed out") as error:
        pdf_export.export_pdf(source, tmp_path, timeout_seconds=1)
    assert error.value.timed_out is True
    assert error.value.return_code is None
    assert error.value.diagnostics.attempts == 2
    assert len(error.value.stdout_tail) == 20 and error.value.stdout_tail[0] == "out-5"
    assert len(error.value.stderr_tail) == 20 and error.value.stderr_tail[-1] == "err-23"
    assert not (settings.storage_dir / ".lo-profile").exists()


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
    with pytest.raises(pdf_export.PdfExportError) as error:
        pdf_export.export_pdf(source, tmp_path, timeout_seconds=2)
    assert error.value.return_code == returncode
    assert error.value.stderr_tail == ["failed"]
    assert error.value.output_exists is False
    assert error.value.__cause__ is error.value.cause


def test_pdf_export_retries_with_a_fresh_persistent_profile(tmp_path, monkeypatch):
    source = tmp_path / "retry.docx"
    source.write_bytes(b"docx")
    profile = settings.storage_dir / ".lo-profile"
    monkeypatch.setattr(pdf_export, "find_soffice", lambda: "C:/Program Files/LibreOffice/soffice.exe")
    calls = 0

    def fake_run(args, **kwargs):
        nonlocal calls
        calls += 1
        marker = profile / "attempt-marker"
        if calls == 1:
            marker.write_text("failed", encoding="utf-8")
            return subprocess.CompletedProcess(args, 1, b"first stdout", b"first stderr")
        assert not marker.exists()
        (tmp_path / "retry.pdf").write_bytes(b"%PDF /Type /Page")
        return subprocess.CompletedProcess(args, 0, b"second stdout", b"second stderr")

    monkeypatch.setattr(pdf_export.subprocess, "run", fake_run)
    result = pdf_export.export_pdf(source, tmp_path, timeout_seconds=3)
    assert calls == 2
    assert result.diagnostics.attempts == 2
    assert result.diagnostics.stdout_tail == ["second stdout"]
    assert profile.is_dir()


def test_pdf_export_accepts_nonzero_exit_if_pdf_is_valid(tmp_path, monkeypatch):
    source = tmp_path / "valid.docx"
    source.write_bytes(b"docx")
    monkeypatch.setattr(pdf_export, "find_soffice", lambda: "soffice.exe")

    def fake_run(args, **kwargs):
        (tmp_path / "valid.pdf").write_bytes(b"%PDF /Type /Page")
        return subprocess.CompletedProcess(args, 1, b"created pdf", b"exit warning")

    monkeypatch.setattr(pdf_export.subprocess, "run", fake_run)
    result = pdf_export.export_pdf(source, tmp_path, timeout_seconds=3)
    assert result.pdf_path.is_file()
    assert result.diagnostics.return_code == 1
    assert result.diagnostics.output_size_bytes > 0


def test_profile_cleanup_retries_permission_error_without_failing(tmp_path, monkeypatch):
    profile = tmp_path / "profile"
    profile.mkdir()
    real_rmtree = shutil.rmtree
    calls = 0

    def sometimes_locked(path, *args, **kwargs):
        nonlocal calls
        calls += 1
        if calls == 1:
            raise PermissionError("profile still in use")
        return real_rmtree(path, *args, **kwargs)

    monkeypatch.setattr(pdf_export.shutil, "rmtree", sometimes_locked)
    assert pdf_export._remove_profile(profile) is True
    assert calls == 2 and not profile.exists()


def test_temporary_profile_cleanup_failure_does_not_fail_export(tmp_path, monkeypatch):
    source = tmp_path / "valid.docx"
    source.write_bytes(b"docx")
    temporary_profile = tmp_path / "temporary-profile"
    temporary_profile.mkdir()
    monkeypatch.setattr(pdf_export, "find_soffice", lambda: "soffice.exe")
    monkeypatch.setattr(pdf_export, "_create_profile", lambda **kwargs: (temporary_profile, True))
    monkeypatch.setattr(pdf_export, "_remove_profile", lambda profile: False)

    def fake_run(args, **kwargs):
        (tmp_path / "valid.pdf").write_bytes(b"%PDF /Type /Page")
        return subprocess.CompletedProcess(args, 0, b"", b"")

    monkeypatch.setattr(pdf_export.subprocess, "run", fake_run)
    result = pdf_export.export_pdf(source, tmp_path, timeout_seconds=3)
    assert result.pdf_path.is_file()
    assert result.diagnostics.output_size_bytes > 0


def test_persistent_profile_falls_back_only_when_creation_fails(tmp_path, monkeypatch):
    storage = settings.storage_dir
    storage.mkdir(parents=True)
    (storage / ".lo-profile").write_text("not a directory", encoding="utf-8")
    profile, is_temporary = pdf_export._create_profile()
    assert is_temporary is True
    assert profile.is_dir() and profile != storage / ".lo-profile"
    assert pdf_export._remove_profile(profile) is True


def test_profile_lock_serializes_concurrent_pdf_conversions(tmp_path, monkeypatch):
    monkeypatch.setattr(pdf_export, "find_soffice", lambda: "soffice.exe")
    active = 0
    maximum_active = 0
    counter_lock = threading.Lock()

    def fake_run(args, **kwargs):
        nonlocal active, maximum_active
        with counter_lock:
            active += 1
            maximum_active = max(maximum_active, active)
        time.sleep(0.02)
        source = Path(args[-1])
        output_dir = Path(args[args.index("--outdir") + 1])
        (output_dir / f"{source.stem}.pdf").write_bytes(b"%PDF /Type /Page")
        with counter_lock:
            active -= 1
        return subprocess.CompletedProcess(args, 0, b"", b"")

    monkeypatch.setattr(pdf_export.subprocess, "run", fake_run)
    sources = []
    for index in range(2):
        source = tmp_path / f"parallel-{index}.docx"
        source.write_bytes(b"docx")
        sources.append(source)

    def convert(source):
        return pdf_export.export_pdf(source, tmp_path / f"job-{source.stem}", timeout_seconds=3)

    with ThreadPoolExecutor(max_workers=2) as executor:
        results = list(executor.map(convert, sources))
    assert all(result.pdf_path.is_file() for result in results)
    assert maximum_active == 1


def test_pdf_diagnostic_cli_prints_conversion_details(tmp_path, monkeypatch, capsys):
    source = tmp_path / "report.docx"
    source.write_bytes(b"docx")
    monkeypatch.setattr(settings, "storage_dir", tmp_path / "diagnostic-storage")

    def fake_export(input_path, job_folder):
        assert Path(input_path).name == "input.docx"
        output = Path(job_folder) / "input.pdf"
        output.write_bytes(b"%PDF /Type /Page")
        details = pdf_export.PdfExportDiagnostics(
            return_code=0, timed_out=False, stdout_tail=["converted"], stderr_tail=[],
            command_line="soffice --headless --convert-to pdf --outdir <output-folder> <input.docx>",
            elapsed_seconds=1.25, output_exists=True, output_size_bytes=16,
        )
        return pdf_export.PdfExportResult(output, 1, details)

    monkeypatch.setattr(pdf_export, "export_pdf", fake_export)
    assert pdf_export.main([str(source)]) == 0
    output = capsys.readouterr().out
    assert "return_code: 0" in output
    assert "stdout_tail:" in output and "converted" in output
    assert "command_line:" in output and "elapsed_seconds: 1.25" in output
    assert "output_exists: True" in output and "pdf_size_bytes:" in output
