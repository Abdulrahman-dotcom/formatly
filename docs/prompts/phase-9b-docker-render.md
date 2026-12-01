Continue Formatly. Read AGENTS.md and docs/PROGRESS.md first. Phase 9 (export and API) must be finished and its tests green before you start; if docs/PROGRESS.md does not say so, stop and tell me.

We are now on PHASE 9b: package the back end for free hosting on Render (Docker). Build only this. The front end will be hosted separately on Netlify or Vercel later and will call this API from another address, so cross-origin settings matter. The budget is zero, so the free Render plan is the target: about 512 MB of RAM, the service sleeps after 15 minutes without traffic and takes about a minute to wake, and its disk is wiped on every restart, spin-down or redeploy. Design for that.

FILES
- Dockerfile
- .dockerignore
- render.yaml (a Render Blueprint)
- scripts/smoke_test.py
- docs/DEPLOY.md (step-by-step instructions for me, written for a beginner, using Windows PowerShell where commands are needed)
- app/config.py, app/main.py, app/export/pdf_export.py: only the small changes listed below
- tests/test_deploy_config.py
- docs/PROGRESS.md and README.md: update

DOCKERFILE
- Base image: python:3.12-slim (Debian).
- Install LibreOffice for Word-to-PDF with as few packages as possible: libreoffice-writer and libreoffice-core with --no-install-recommends, plus fonts. Install fonts-liberation (Liberation Serif is metric-compatible with Times New Roman, so page breaks in the PDF match Word) and fonts-dejavu-core. Clean the apt lists in the same RUN layer to keep the image small.
- Create a non-root user. Set HOME to a writable directory for that user (LibreOffice needs it) and make storage/ writable.
- Copy requirements.txt first and install with pip --no-cache-dir for layer caching, then copy the app code (app/, templates/, frontend/ if it has content, docs are not needed).
- Environment defaults: SOFFICE_PATH=/usr/bin/soffice, MAX_CONCURRENT_JOBS=1, MAX_UPLOAD_MB=10, PYTHONUNBUFFERED=1, PYTHONDONTWRITEBYTECODE=1.
- Start command must listen on the port Render provides: uvicorn app.main:app --host 0.0.0.0 --port ${PORT:-8000} (use a shell-form or a small entrypoint script so the variable is expanded). One worker only (memory).
- HEALTHCHECK is optional; if you add one use /api/health.
- Do not bake the samples, storage, .venv, .git, tests caches or .env into the image (.dockerignore).

RENDER BLUEPRINT (render.yaml)
- One web service, runtime docker, plan free, a region closest to West Africa that Render offers (tell me which one you chose and why), healthCheckPath /api/health, autoDeploy on push.
- envVars: ALLOWED_ORIGINS (sync: false, so I set it in the dashboard), MAX_CONCURRENT_JOBS=1, MAX_UPLOAD_MB=10, RETENTION_HOURS=24 (use the name my config already uses; check app/config.py), SOFFICE_PATH=/usr/bin/soffice.
- Do not put secrets in the file.

SMALL CODE CHANGES (keep everything else as is)
1. app/config.py: PORT and the settings above are read from the environment; ALLOWED_ORIGINS accepts a comma-separated list and also the single value "*" only if I set it explicitly (default: empty = same-origin only). Add an API_BASE_URL setting only if you need it; otherwise do not add it.
2. app/main.py: CORS must allow the listed origins with methods GET, POST, DELETE, OPTIONS, the Content-Type header, and expose the Content-Disposition header so the browser can read download file names. No credentials. Add a GET / route that returns a small JSON message ({"name": "Formatly API", "docs": "/docs"}) when frontend/index.html is empty, and serves the front end when it is not.
3. Wake-up friendliness: /api/health must answer quickly (no LibreOffice call, no file work). Add "uptime_seconds" and "started_at" to its JSON so the front end can tell a freshly woken server from a warm one. Keep "pdf_available" (check that the soffice file exists and is executable; do not launch it in the health check).
4. Memory visibility (Linux only; guard so Windows still works): read the process's resident memory from /proc/self/status (VmRSS and VmHWM) and include "memory_mb" in /api/health. Around each PDF conversion log, on the server only, the peak memory of the conversion child process if you can measure it cheaply (for example by reading /proc of the child while it runs, or by wrapping with /usr/bin/time -v when available); if it cannot be done reliably, log the server's memory before and after instead. I need this to learn whether LibreOffice fits in 512 MB.
5. pdf_export.py: if the LibreOffice child is killed (return code -9 or 137, which usually means out of memory), raise PdfExportError with the friendly message "The server ran out of memory making the PDF. Your Word file is ready." The job still succeeds with the Word file, and the warning appears in the report.
6. Startup self-cleanup: delete everything in storage/jobs at startup (the free plan's disk is wiped on restart anyway, and old folders must never block disk space), then continue as before.
7. Large uploads on a small server: while reading the upload, stop at MAX_UPLOAD_MB and return the 413 error already specified. The friendly message must mention the actual limit in MB.

SMOKE TEST (scripts/smoke_test.py)
- Usage: python scripts/smoke_test.py <base_url> <path to a .docx> [--outputs both]
- Uses httpx (already installed). Steps: GET /api/health (print status, pdf_available, uptime, memory_mb; time it, and retry for up to 120 seconds with a visible "waiting for the server to wake up" message because a sleeping Render service takes about a minute), GET /api/templates, POST /api/jobs with the file, print the report summary (chapters, heading counts, warnings, needs_review count, PDF page count), time the whole job, then download the docx and the pdf into a folder smoke-output/ and print their sizes and whether the PDF starts with %PDF. Exit code 0 only if everything worked; if the PDF failed but the Word file worked, print a clear warning and exit with code 2.
- No dependencies beyond httpx and the standard library.

DOCS (docs/DEPLOY.md), for a beginner
1. Put the project on GitHub (create an empty repository, then the exact git remote add and git push commands; the default branch is master). Explain that .env, storage and samples are ignored and must never be committed.
2. Create a Render account (no card needed on the free plan, but say to check the current sign-up page because Render changes this) and create the service from the Blueprint (render.yaml) or manually with these settings.
3. Set ALLOWED_ORIGINS to the future Netlify/Vercel address (explain that it can be updated later in the dashboard without redeploying code).
4. How to read the logs, how to see memory_mb in /api/health, how to run scripts/smoke_test.py against the live URL.
5. What to expect on the free plan (sleep after 15 minutes, about a minute to wake, restarts at any time, disk wiped) and what to try if PDF export runs out of memory (lower MAX_UPLOAD_MB, keep MAX_CONCURRENT_JOBS=1, try the paid starter instance later).
6. Optional: how to build and run the same image locally with Docker Desktop (docker build -t formatly . and docker run -p 8000:8000 formatly) to test before pushing. Say clearly that this is optional.

TESTS (tests/test_deploy_config.py; they must run without Docker or Render)
- Config reads PORT, ALLOWED_ORIGINS (empty, single, comma-separated with spaces, "*"), MAX_UPLOAD_MB and MAX_CONCURRENT_JOBS from the environment.
- CORS: with ALLOWED_ORIGINS="https://example.netlify.app", a preflight OPTIONS request from that origin to /api/jobs is allowed; from another origin it is not; Content-Disposition is exposed on a download response.
- /api/health returns quickly, includes uptime_seconds, started_at, pdf_available and memory_mb (None or a number; never crashes on Windows).
- The out-of-memory message appears when the fake soffice exits with 137 (reuse the fake soffice approach from the Phase 9 tests).
- Startup cleanup removes old job folders from a temporary storage path.
- A test that parses render.yaml with PyYAML and checks: runtime docker, plan free, healthCheckPath /api/health, no secret values. Add PyYAML to requirements.txt only if it is not already there (it was installed as a dependency; tell me which you did).
- A test that reads the Dockerfile as text and checks it installs fonts-liberation, uses a non-root USER, and starts uvicorn on ${PORT}.
- All earlier tests still pass.

RULES
- Do not change the detector, loader or formatting behaviour. Text in documents must never change.
- Do not build the web interface. Do not add paid services or anything that needs a credit card.
- You cannot run Python or Docker, so re-read your code, the Dockerfile and render.yaml against every rule and test before finishing, and tell me anything you are unsure about. In particular tell me which Debian package names you used for LibreOffice and why.
- Update docs/PROGRESS.md (mark Phase 9b done, list what exists, what is deliberately not done, and the next 3 tasks), commit with a clear message, and tell me exactly what to run to verify.
