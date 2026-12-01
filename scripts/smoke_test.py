"""Check a deployed Formatly API using only httpx and the standard library."""
from __future__ import annotations

import argparse
from pathlib import Path
import sys
import time

import httpx


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("base_url", help="API base URL, for example https://formatly-api.onrender.com")
    parser.add_argument("document", type=Path, help="path to an existing .docx file")
    parser.add_argument("--outputs", choices=("both",), default="both")
    args = parser.parse_args()
    if not args.document.is_file() or args.document.suffix.lower() != ".docx":
        print("Choose an existing .docx file.", file=sys.stderr)
        return 1

    base_url = args.base_url.rstrip("/")
    deadline = time.monotonic() + 120
    print("Checking API health (a sleeping server may take up to about a minute to wake)...")
    health = None
    with httpx.Client(timeout=30.0, follow_redirects=True) as client:
        while time.monotonic() < deadline:
            started = time.perf_counter()
            try:
                timeout = min(10.0, max(1.0, deadline - time.monotonic()))
                response = client.get(f"{base_url}/api/health", timeout=timeout)
                elapsed = time.perf_counter() - started
                print(f"health_status: {response.status_code}; request_seconds: {elapsed:.2f}")
                if response.is_success:
                    health = response.json()
                    break
            except httpx.HTTPError as exc:
                elapsed = time.perf_counter() - started
                print(f"health request failed after {elapsed:.2f}s ({type(exc).__name__})")
            if time.monotonic() < deadline:
                print("waiting for the server to wake up")
                time.sleep(min(5, max(0, deadline - time.monotonic())))
        if health is None:
            print("The API did not become healthy within 120 seconds.", file=sys.stderr)
            return 1

        print(f"pdf_available: {health.get('pdf_available')}")
        print(f"uptime_seconds: {health.get('uptime_seconds')}")
        print(f"memory_mb: {health.get('memory_mb')}")

        templates_response = client.get(f"{base_url}/api/templates")
        if not templates_response.is_success:
            print(f"Template request failed: {templates_response.status_code} {templates_response.text}", file=sys.stderr)
            return 1
        templates = templates_response.json()
        print(f"templates: {len(templates)}")

        job_started = time.perf_counter()
        with args.document.open("rb") as document_file:
            response = client.post(
                f"{base_url}/api/jobs",
                data={"template_id": "general-academic", "outputs": args.outputs},
                files={"file": (args.document.name, document_file,
                                "application/vnd.openxmlformats-officedocument.wordprocessingml.document")},
            )
        job_seconds = time.perf_counter() - job_started
        if response.status_code != 201:
            print(f"Job failed: {response.status_code} {response.text}", file=sys.stderr)
            return 1

        job = response.json()
        report = job.get("report", {})
        needs_review = report.get("needs_review") or []
        print(f"chapters: {report.get('chapter_count', len(report.get('chapters', [])))}")
        print(f"heading_counts: {report.get('heading_counts', {})}")
        print(f"warnings: {report.get('warnings', [])}")
        print(f"needs_review_count: {len(needs_review)}")
        print(f"pdf_page_count: {report.get('pdf_page_count')}")
        print(f"job_seconds: {job_seconds:.2f}")

        output_dir = Path("smoke-output")
        output_dir.mkdir(parents=True, exist_ok=True)
        downloads = job.get("downloads", {})
        if "docx" not in downloads:
            print("The job did not return a Word download.", file=sys.stderr)
            return 1
        docx_response = client.get(f"{base_url}{downloads['docx']}")
        if not docx_response.is_success:
            print(f"Word download failed: {docx_response.status_code}", file=sys.stderr)
            return 1
        docx_path = output_dir / f"{job.get('id', 'formatly')}-formatted.docx"
        docx_path.write_bytes(docx_response.content)
        print(f"docx_size_bytes: {len(docx_response.content)}")

        if "pdf" not in downloads:
            print("Warning: PDF export failed; the Word file is available.")
            return 2
        pdf_response = client.get(f"{base_url}{downloads['pdf']}")
        if not pdf_response.is_success:
            print(f"Warning: PDF download failed ({pdf_response.status_code}); the Word file is available.")
            return 2
        pdf_path = output_dir / f"{job.get('id', 'formatly')}-formatted.pdf"
        pdf_path.write_bytes(pdf_response.content)
        starts_pdf = pdf_response.content.startswith(b"%PDF")
        print(f"pdf_size_bytes: {len(pdf_response.content)}")
        print(f"pdf_starts_with_signature: {starts_pdf}")
        if not starts_pdf:
            print("The downloaded PDF does not start with the %PDF signature.", file=sys.stderr)
            return 1
        print(f"Saved outputs in {output_dir.resolve()}")
        return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except httpx.HTTPError as exc:
        print(f"Request failed: {exc}", file=sys.stderr)
        raise SystemExit(1)
