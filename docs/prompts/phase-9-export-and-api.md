Continue Formatly. Read AGENTS.md and docs/PROGRESS.md first. Phase 4 (sections and page numbering) must be finished and its tests green before you start; if docs/PROGRESS.md does not say so, stop and tell me.

We are now on PHASE 9 (export) plus a small API, built before Phases 5 to 8 so the whole pipeline can be used end to end. Build only this. Phases 5 to 8 (front matter pages, table of contents, APA references, equations and code) come later and will plug into the same pipeline.

GOAL
A user can send a .docx and a template id over HTTP, choose the output (docx, pdf or both), get back a report of what was found and done, and download the file or files. Word output is the formatted .docx the engine already makes. PDF output is that same .docx converted with LibreOffice, so the PDF always matches the Word file.

FILES
- app/export/docx_export.py: copy or save the formatted .docx to the job folder under a clean name.
- app/export/pdf_export.py: convert a .docx to PDF with headless LibreOffice.
- app/pipeline.py: run_job(input_path, template_id, outputs) -> JobResult, which calls the detector, the formatting engine and the exporters, and returns everything the API needs.
- app/jobs.py: job storage and cleanup.
- app/main.py: the FastAPI app (replace the empty placeholder).
- app/config.py: settings (replace the empty placeholder). Read from environment variables with safe defaults; .env.example lists them.
- tests/test_export.py, tests/test_pipeline.py, tests/test_api.py
- docs/API.md: document every endpoint with example requests and responses.
- docs/PROGRESS.md and README.md: update (how to install LibreOffice, how to run the server).

PDF EXPORT (app/export/pdf_export.py)
- Find LibreOffice in this order: the SOFFICE_PATH environment variable, `soffice` or `soffice.exe` on PATH, then the usual Windows install folders (C:\Program Files\LibreOffice\program\soffice.exe and C:\Program Files (x86)\LibreOffice\program\soffice.exe), then the usual Linux and macOS locations.
- Convert with: soffice --headless --norestore --convert-to pdf --outdir <job folder> <file>. Give every conversion its own temporary user profile directory (-env:UserInstallation=file:///...) so two conversions at once never lock each other, and delete that directory afterwards.
- Timeout of 120 seconds (configurable). Kill the process on timeout.
- If LibreOffice is not found, fails, times out, or produces no file, raise a clear PdfExportError with a friendly message ("PDF export needs LibreOffice installed. Word output is still available."). The job must still return the Word file when the PDF fails, with the failure listed in the result warnings.
- Return the PDF page count (read it from the PDF; use a small dependency-free approach such as counting /Type /Page objects, or add pypdf to requirements.txt if you prefer; tell me which).
- Never run user-supplied text through a shell. Pass arguments as a list, never as a string with shell=True.

JOB STORAGE (app/jobs.py)
- Each upload gets a random job id (uuid4 hex) and a folder storage/jobs/<id>/ holding the original (input.docx), the formatted .docx and the PDF if requested, and a result.json.
- Never use the uploaded file's name for a path. Keep the original name only as display text, sanitised (strip path parts and control characters, limit length).
- Cleanup: delete job folders older than the retention period (default 24 hours, configurable) on startup and once an hour while the server runs (a background task). Provide delete_job(id) and a DELETE endpoint so a user can remove their files immediately.
- Add storage/jobs/ to .gitignore (storage/ is already ignored; confirm).

API (app/main.py, FastAPI)
- GET /api/health: {"status": "ok", "pdf_available": true or false, "version": "..."}.
- GET /api/templates: the list from list_templates().
- POST /api/jobs (multipart form): file (the .docx), template_id (default general-academic), outputs (a comma-separated string or repeated field: docx, pdf, both; default both). Validate in this order and return a clear JSON error with the right status code each time: missing file (422), wrong extension or content type is not a zip (415), empty file (400), larger than MAX_UPLOAD_MB (default 25) (413), unknown template (404), unknown outputs value (422), file that python-docx cannot open (422 with the friendly detector message). Check the size while reading so a huge upload is rejected early. Check that the file really is a zip with word/document.xml inside.
- On success return 201 with: job id, original display name, template id, outputs requested, status "done", the report, and download links. The report has: title, chapters, heading counts per level, front matter list, back matter list, cover page lines, captions, needs_review items (text, confidence, reasons), formatting counts, warnings (strings), sections created if Phase 4 provides it, pdf page count if available, and timing in seconds.
- GET /api/jobs/{id}: the same JSON again (404 if the job is gone or expired).
- GET /api/jobs/{id}/download/docx and /download/pdf: stream the file with Content-Disposition and a friendly file name built from the original name plus "-formatted" (sanitised). 404 with a clear message if that output was not produced or has expired. Correct media types.
- DELETE /api/jobs/{id}: remove the job's files, return 204.
- Processing is synchronous for now (a typical document takes seconds). Run the blocking work in a thread (run_in_threadpool) so the server stays responsive, and limit to MAX_CONCURRENT_JOBS (default 2) with a semaphore; extra requests wait.
- CORS: allow the origins listed in the ALLOWED_ORIGINS environment variable (default: none; same-origin only). Serve the frontend/ folder as static files at "/" when frontend/index.html is not empty; the API stays under /api.
- Security: no user path ever reaches the file system unsanitised; no user text in shell commands; error responses never include stack traces or server paths; log errors on the server only. Add basic security headers (X-Content-Type-Options: nosniff).
- Error format everywhere: {"error": {"code": "...", "message": "..."}} with a friendly message a student can understand.
- Run command: `uvicorn app.main:app --reload`. Add it to README.md.

RULES
- Do not change the detector, the loader, or the Phase 3 and 4 formatting behaviour unless you find a real bug, and tell me if you do. Text in the document must never change.
- Do not build the web interface itself, and do not build Phases 5 to 8.
- All values (limits, retention, timeouts) come from config, none hard-coded in the logic.
- Windows first: pathlib and UTF-8 everywhere; handle the case where an output file is open in Word (retry once, then give a friendly error).
- Do not add dependencies other than what is needed; tell me about each one you add (python-multipart and httpx are already in requirements.txt).

TESTS
- tests/test_api.py with FastAPI's TestClient and temporary storage (set the storage and retention settings through config, never use the real storage folder):
  - health and templates endpoints
  - successful upload of each of the four samples in samples/messy (skip a test if its file is missing) with outputs docx: returns 201, the report numbers equal the detector's numbers for that sample, the docx download works and opens with python-docx, the text equals the formatted text
  - outputs both: the PDF part is skipped when LibreOffice is not installed (use a fixture that checks pdf_available), and when it is installed the PDF starts with %PDF and has at least one page
  - when LibreOffice is missing the job still succeeds with the Word file and a warning (simulate by pointing SOFFICE_PATH at a missing file)
  - every validation error listed above, with its status code and error code
  - path traversal attempt in the file name ("../../x.docx") stays inside the job folder
  - an expired job returns 404; the cleanup removes folders older than the retention period (set retention to 0 in the test)
  - DELETE removes the files; a second DELETE returns 404
  - two uploads at once both succeed (use threads)
- tests/test_export.py: docx_export naming and sanitising; pdf_export with a fake soffice (a tiny script in tmp_path that writes a dummy PDF, or monkeypatching subprocess) to test timeout, failure and missing output without needing LibreOffice
- tests/test_pipeline.py: run_job for sample b with outputs docx; unknown template; a corrupted file
- All earlier tests must still pass.

You cannot run Python, so re-read your code against every test and every rule before finishing and tell me anything you are unsure about. Update docs/PROGRESS.md (mark this phase done; list endpoints and what exists; what is deliberately not done; the next 3 tasks), commit with a clear message, and tell me exactly what to run to verify, including how to start the server and try the API from PowerShell.
