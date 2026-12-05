# Formatly API

The API is synchronous: uploads wait for a formatting slot and then return a completed job. The default upload limit is 25 MB, display names are limited to 120 characters, job retention is 24 hours, and at most two formatting jobs run at once. Configure these with `MAX_UPLOAD_MB`, `MAX_DISPLAY_NAME_LENGTH`, `JOB_RETENTION_HOURS`, and `MAX_CONCURRENT_JOBS`.

Start the server with `uvicorn app.main:app --reload`. Examples below use PowerShell and `http://127.0.0.1:8000`.

All errors use this shape:

```json
{"error":{"code":"unsupported_file","message":"Upload a valid .docx Word document."}}
```

Processing failures also include a safe stage name and a reference job ID, for example `{"error":{"code":"processing_failed","message":"We could not format this document. Please check the file and try again.","stage":"sections","reference":"0123456789abcdef0123456789abcdef"}}`. The server log records the stage, exception class and sanitized message, full traceback, reference ID, and upload size. Document text, uploaded filenames, and entered cover details are redacted from these diagnostics.

## `GET /api/health`

Returns service and PDF converter status.

```powershell
Invoke-RestMethod http://127.0.0.1:8000/api/health
```

```json
{"status":"ok","pdf_available":true,"version":"0.1.0"}
```

`pdf_available` is false when LibreOffice cannot be found. DOCX exports remain available.

## `GET /api/templates`

Returns the validated template list.

```powershell
Invoke-RestMethod http://127.0.0.1:8000/api/templates
```

```json
[{"id":"general-academic","name":"General Academic","description":"A general academic project write-up format."}]
```

## `POST /api/jobs`

Send multipart form data with a `.docx` file, optional `template_id` (default `general-academic`), and `outputs` (default `both`). Choose `docx`, `pdf`, or `both`. `outputs` may be comma-separated or sent more than once. Optional `cover_mode` accepts `keep` (default) or `generate`; `generate` also accepts `title`, `author`, `matric_number`, `department`, `faculty`, `institution`, `degree`, `supervisor`, and `month_year`. Each detail is optional text (200 characters maximum, or 300 for title), with whitespace normalized and control characters rejected. Leave `month_year` empty if it is unknown; the service never guesses it. Details are not written to server logs. Optional `toc_mode` accepts `generate` (default) or `keep`.

TOC page-number passes use `TOC_PAGE_NUMBERS=auto` by default and convert the Word document to PDF twice through the existing locked LibreOffice profile; `TOC_PASS_TIMEOUT_SECONDS` caps each pass along with `PDF_EXPORT_TIMEOUT_SECONDS`. The last pass PDF is reused as the downloadable PDF when requested, so no extra final conversion is needed. Set `TOC_PAGE_NUMBERS=off` to skip page calculation; Word fields remain available to update manually.

`RELEASE_GATE=integrity` (the default) blocks a successful job only when the formatted Word package is missing/corrupt or original content fails integrity checks. Layout findings are warnings, not blockers. PDF export failures, including timeouts and memory exhaustion, also leave the Word output available when `outputs=both`; the report sets `pdf_status` to `failed`, includes a friendly `pdf_failure_reason`, and adds a warning. Set `RELEASE_GATE=off` to disable integrity release blocking.

`QUALITY_COMPARE_ORIGINAL_PDF=false` (the default) skips the extra LibreOffice conversion of the original document used for page-count comparison. `app.diagnose` always attempts this comparison when LibreOffice is available. `JOB_TIME_BUDGET_SECONDS=120` bounds optional work: after the budget expires, TOC page numbers remain as Word-updateable fields and PDF quality checks are skipped with a warning; requested output conversion is still attempted. The job report includes `conversions` (LibreOffice attempts, including retries) and `step_seconds` (elapsed seconds for measured pipeline and conversion steps).

```powershell
$job = curl.exe -sS -F "file=@samples/messy/sample-b-fake-headings-bold-only.docx;type=application/vnd.openxmlformats-officedocument.wordprocessingml.document" -F "template_id=general-academic" -F "outputs=both" http://127.0.0.1:8000/api/jobs | ConvertFrom-Json
$job
```

To opt in to generated pages, add fields to the same multipart request:

```powershell
$job = curl.exe -sS -F "file=@samples/messy/sample-b-fake-headings-bold-only.docx;type=application/vnd.openxmlformats-officedocument.wordprocessingml.document" -F "outputs=docx" -F "cover_mode=generate" -F "title=Effects of Study Habits on Academic Performance" -F "author=Sample Student" -F "matric_number=2020/12345" -F "department=Computer Science" -F "institution=Example University" -F "degree=Bachelor of Science" -F "supervisor=Dr. Sample" -F "month_year=November 2026" http://127.0.0.1:8000/api/jobs | ConvertFrom-Json
```

Success returns HTTP 201:

```json
{
  "id":"0123456789abcdef0123456789abcdef",
  "job_id":"0123456789abcdef0123456789abcdef",
  "original_name":"sample-b-fake-headings-bold-only.docx",
  "template_id":"general-academic",
  "outputs":["docx","pdf"],
  "status":"done",
  "report":{
    "title":"Example project title",
    "chapters":["CHAPTER ONE: INTRODUCTION"],
    "chapter_count":1,
    "heading_counts":{"level_1":1,"level_2":2,"level_3":0},
    "front_matter":["Abstract"],
    "back_matter":["References"],
    "cover_page_lines":["Example project title"],
    "captions":[],
    "needs_review":[],
    "formatting_counts":{"headings_level_1":1,"headings_level_2":2,"headings_level_3":0,"body_paragraphs":10,"captions":0,"table_cells":0,"merged_chapter_titles":0,"empty_paragraphs":0,"redundant_page_breaks_removed":0,"sections_created":2,"section_numbering":[false,true]},
    "warnings":[],
    "cover_generated":false,
    "replaced_cover_lines":[],
    "front_matter_omitted_lines":[],
    "sections_created":2,
    "pdf_page_count":12,
    "timing_seconds":2.31
  },
  "downloads":{"docx":"/api/jobs/0123456789abcdef0123456789abcdef/download/docx","pdf":"/api/jobs/0123456789abcdef0123456789abcdef/download/pdf"}
}
```

The report values above are an example; actual counts depend on the document. If PDF conversion fails, the completed job still includes a DOCX download and a warning. The job's `outputs` records the requested formats, and `downloads` lists the files that were produced.

The report includes `toc_generated`, `toc_entries`, `lists_generated`, `replaced_toc_lines`, and `toc_page_numbers` (`computed`, `pending-in-word`, or `off`). When automatic page calculation is unavailable, entries display a dash and the report explains how to update fields in Word. A typed contents/list page is replaced only when every entry is safe plain text ending with a page number; otherwise it is retained with a warning.

With `cover_mode=generate`, `cover_generated` reports whether pages were built, `replaced_cover_lines` lists the exact original cover text removed, and `front_matter_omitted_lines` identifies template lines skipped because details were missing. Warnings include the removed text and missing details. If detected cover paragraphs contain protected Word content, the original cover is kept and no generated pages are inserted. Requests without `cover_mode` keep the existing content unchanged.

Common validation statuses: missing file 422 (`missing_file`); unsupported extension, content type, or non-DOCX ZIP 415 (`unsupported_file`); empty upload 400 (`empty_file`); size limit exceeded 413 (`file_too_large`); unknown template 404 (`unknown_template`); unsupported outputs 422 (`unknown_outputs`); damaged DOCX 422 (`invalid_docx`).

To run the local stage diagnostic without changing the source document:

```powershell
.\.venv\Scripts\python.exe -m app.diagnose "C:\path\to\student-document.docx" --template general-academic
```

It reports timings and outcomes for reading, detection, formatting, front matter, section setup, and PDF export when LibreOffice is available. It prints the traceback for failed stages and counts images, tables, text boxes, content controls, comments, tracked changes, fields, section breaks, equations, and footnotes. Temporary outputs are removed when it finishes.

To download files from PowerShell:

```powershell
Invoke-WebRequest "http://127.0.0.1:8000$($job.downloads.docx)" -OutFile .\formatted.docx
if ($job.downloads.pdf) {
  Invoke-WebRequest "http://127.0.0.1:8000$($job.downloads.pdf)" -OutFile .\formatted.pdf
}
```

## `GET /api/jobs/{id}`

Returns the same job JSON as the successful upload response. Expired, deleted, or unknown jobs return 404.

```powershell
Invoke-RestMethod "http://127.0.0.1:8000/api/jobs/$($job.id)"
```

Success is HTTP 200 with the same JSON shape shown for `POST /api/jobs`, including the `id`, report, and available download links.

## `GET /api/jobs/{id}/download/docx` and `/download/pdf`

Streams a produced file with an appropriate media type and a sanitized `<original-name>-formatted` download name. Missing or expired outputs return 404.

```powershell
Invoke-WebRequest "http://127.0.0.1:8000/api/jobs/$($job.id)/download/docx" -OutFile .\formatted.docx
Invoke-WebRequest "http://127.0.0.1:8000/api/jobs/$($job.id)/download/pdf" -OutFile .\formatted.pdf
```

Success is HTTP 200. DOCX responses use `application/vnd.openxmlformats-officedocument.wordprocessingml.document`; PDF responses use `application/pdf`. The response includes a `Content-Disposition: attachment` filename such as `sample-b-formatted.docx`.

## `DELETE /api/jobs/{id}`

Deletes the original upload, outputs, and job report. Success is HTTP 204; an unknown or already deleted job returns 404.

```powershell
Invoke-WebRequest "http://127.0.0.1:8000/api/jobs/$($job.id)" -Method Delete
```

Success returns HTTP 204 with an empty body.

## CORS and cleanup

Same-origin access is the default. Set `ALLOWED_ORIGINS` to a comma-separated list of browser origins to allow cross-origin requests. Expired jobs are removed on startup and then at the interval in `CLEANUP_INTERVAL_HOURS` (one hour by default).
