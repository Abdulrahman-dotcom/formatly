from __future__ import annotations

from pathlib import Path
import subprocess
import time

from fastapi import FastAPI
from fastapi.responses import Response
from fastapi.testclient import TestClient
import yaml

from app import main
from app.config import Settings, settings
from app.export import pdf_export


ROOT = Path(__file__).resolve().parents[1]


def test_settings_read_render_environment(monkeypatch):
    for name, value, expected in [
        ("ALLOWED_ORIGINS", "", []),
        ("ALLOWED_ORIGINS", "https://one.example", ["https://one.example"]),
        ("ALLOWED_ORIGINS", " https://one.example, https://two.example ",
         ["https://one.example", "https://two.example"]),
        ("ALLOWED_ORIGINS", "*", ["*"]),
        ("ALLOWED_ORIGINS", "https://one.example, *", ["https://one.example"]),
    ]:
        monkeypatch.setenv(name, value)
        assert Settings().allowed_origins == expected
    monkeypatch.setenv("PORT", "9123")
    monkeypatch.setenv("MAX_UPLOAD_MB", "10")
    monkeypatch.setenv("MAX_CONCURRENT_JOBS", "1")
    configured = Settings()
    assert configured.port == 9123
    assert configured.max_upload_mb == 10
    assert configured.max_concurrent_jobs == 1


def test_settings_quality_comparison_and_job_budget(monkeypatch):
    monkeypatch.delenv("QUALITY_COMPARE_ORIGINAL_PDF", raising=False)
    monkeypatch.delenv("JOB_TIME_BUDGET_SECONDS", raising=False)
    assert Settings().quality_compare_original_pdf is False
    assert Settings().job_time_budget_seconds == 120

    monkeypatch.setenv("QUALITY_COMPARE_ORIGINAL_PDF", "true")
    monkeypatch.setenv("JOB_TIME_BUDGET_SECONDS", "45")
    configured = Settings()
    assert configured.quality_compare_original_pdf is True
    assert configured.job_time_budget_seconds == 45


def test_cors_preflight_and_download_header_exposure():
    application = FastAPI()
    main.configure_cors(application, ["https://example.netlify.app"])

    @application.get("/api/jobs/example/download/docx")
    async def download():
        return Response(b"docx", headers={"Content-Disposition": 'attachment; filename="file.docx"'})

    with TestClient(application) as client:
        allowed = client.options("/api/jobs", headers={
            "Origin": "https://example.netlify.app",
            "Access-Control-Request-Method": "POST",
            "Access-Control-Request-Headers": "content-type",
        })
        assert allowed.status_code == 200
        assert allowed.headers["access-control-allow-origin"] == "https://example.netlify.app"
        assert "POST" in allowed.headers["access-control-allow-methods"]
        assert "content-type" in allowed.headers["access-control-allow-headers"].lower()
        assert "access-control-allow-credentials" not in allowed.headers

        denied = client.options("/api/jobs", headers={
            "Origin": "https://other.example",
            "Access-Control-Request-Method": "POST",
        })
        assert denied.status_code == 400
        assert "access-control-allow-origin" not in denied.headers

        download = client.get("/api/jobs/example/download/docx",
                              headers={"Origin": "https://example.netlify.app"})
        assert download.status_code == 200
        assert download.headers["access-control-expose-headers"] == "Content-Disposition"


def test_health_is_quick_and_reports_runtime_fields(tmp_path, monkeypatch):
    monkeypatch.setattr(settings, "storage_dir", tmp_path / "storage")
    with TestClient(main.app) as client:
        started = time.perf_counter()
        response = client.get("/api/health")
        elapsed = time.perf_counter() - started
    assert elapsed < 2
    assert response.status_code == 200
    payload = response.json()
    assert payload["uptime_seconds"] >= 0
    assert payload["started_at"]
    assert isinstance(payload["pdf_available"], bool)
    assert payload["memory_mb"] is None or isinstance(payload["memory_mb"], (int, float))
    assert payload["memory_hwm_mb"] is None or isinstance(payload["memory_hwm_mb"], (int, float))


def test_pdf_out_of_memory_error_is_friendly(tmp_path, monkeypatch):
    source = tmp_path / "input.docx"
    source.write_bytes(b"docx")
    monkeypatch.setattr(settings, "storage_dir", tmp_path / "storage")
    monkeypatch.setattr(settings, "pdf_conversion_retries", 0)
    monkeypatch.setattr(pdf_export, "find_soffice", lambda: "fake-soffice")

    def killed(args, **kwargs):
        return subprocess.CompletedProcess(args, 137, b"", b"killed")

    monkeypatch.setattr(pdf_export.subprocess, "run", killed)
    try:
        pdf_export.export_pdf(source, tmp_path / "job")
    except pdf_export.PdfExportError as exc:
        assert str(exc) == "The server ran out of memory making the PDF. Your Word file is ready."
        assert exc.return_code == 137
        assert isinstance(exc.__cause__, subprocess.CalledProcessError)
    else:
        raise AssertionError("Expected a PDF conversion error")


def test_startup_cleanup_removes_only_job_storage(tmp_path, monkeypatch):
    storage = tmp_path / "storage"
    jobs = storage / "jobs"
    old_job = jobs / "old-job"
    old_job.mkdir(parents=True)
    (old_job / "output.docx").write_bytes(b"old")
    profile_file = storage / ".lo-profile" / "keep.txt"
    profile_file.parent.mkdir(parents=True)
    profile_file.write_text("keep", encoding="utf-8")
    monkeypatch.setattr(settings, "storage_dir", storage)
    with TestClient(main.app):
        pass
    assert not old_job.exists()
    assert profile_file.exists()


def test_render_blueprint_has_free_docker_web_service_without_secrets():
    blueprint = yaml.safe_load((ROOT / "render.yaml").read_text(encoding="utf-8"))
    assert len(blueprint["services"]) == 1
    service = blueprint["services"][0]
    assert service["type"] == "web"
    assert service["runtime"] == "docker"
    assert service["plan"] == "free"
    assert service["healthCheckPath"] == "/api/health"
    environment = {item["key"]: item.get("value") for item in service["envVars"]}
    assert environment["QUALITY_COMPARE_ORIGINAL_PDF"] == "false"
    for variable in service["envVars"]:
        if variable["key"] == "ALLOWED_ORIGINS":
            assert variable.get("sync") is False
        else:
            assert "password" not in variable["key"].lower()
            assert "secret" not in variable["key"].lower()
            assert "token" not in variable["key"].lower()


def test_dockerfile_has_requested_runtime_safety_and_port():
    dockerfile = (ROOT / "Dockerfile").read_text(encoding="utf-8")
    assert "fonts-liberation" in dockerfile
    assert "libreoffice-writer" in dockerfile and "libreoffice-core" in dockerfile
    assert "--no-install-recommends" in dockerfile
    assert "USER formatly" in dockerfile
    assert "--port ${PORT:-8000}" in dockerfile
    assert "--workers 1" in dockerfile
