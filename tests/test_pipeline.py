from __future__ import annotations

from pathlib import Path

import pytest

from app.pipeline import PipelineError, run_job


ROOT = Path(__file__).resolve().parents[1]
SAMPLE_B = ROOT / "samples" / "messy" / "sample-b-fake-headings-bold-only.docx"


def test_pipeline_formats_sample_b_to_docx(tmp_path):
    if not SAMPLE_B.is_file():
        pytest.skip("sample B is not present")
    source = tmp_path / "input.docx"
    source.write_bytes(SAMPLE_B.read_bytes())
    result = run_job(source, "general-academic", ["docx"], toc_mode="keep")
    assert result.formatted_docx.is_file()
    assert result.pdf_path is None
    assert "heading_counts" in result.report
    assert "formatting_counts" in result.report


def test_pipeline_rejects_unknown_template(tmp_path):
    if not SAMPLE_B.is_file():
        pytest.skip("sample B is not present")
    source = tmp_path / "input.docx"
    source.write_bytes(SAMPLE_B.read_bytes())
    with pytest.raises(PipelineError, match="Template"):
        run_job(source, "missing-template", ["docx"])


def test_pipeline_rejects_corrupted_document(tmp_path):
    source = tmp_path / "broken.docx"
    source.write_bytes(b"not a word file")
    with pytest.raises(PipelineError, match="could not be opened"):
        run_job(source, "general-academic", ["docx"], toc_mode="keep")
