# Formatly

Formatly formats an uploaded Word project write-up with a selected template and returns a Word document, a PDF, or both. It preserves the uploaded original and removes stored jobs after the configured retention period.

See [docs/PRD.md](docs/PRD.md), [AGENTS.md](AGENTS.md), and [docs/PROGRESS.md](docs/PROGRESS.md) for product requirements, project rules, and build status. The current API is documented in [docs/API.md](docs/API.md).

For the free Render Docker deployment, see the beginner [deployment guide](docs/DEPLOY.md). The repository includes `Dockerfile`, `.dockerignore`, and `render.yaml`; the browser front end is hosted separately and connects through `ALLOWED_ORIGINS`.

## Install

Use Python 3.11 or newer. LibreOffice is required only for PDF output; DOCX output works without it.

On Windows, install LibreOffice from the official LibreOffice download page and make sure `soffice.exe` is available on `PATH`, or set `SOFFICE_PATH` in a `.env` file to its full path (commonly `C:\Program Files\LibreOffice\program\soffice.exe`). On Linux install the `libreoffice` package from your distribution. On macOS install LibreOffice in `/Applications`; Formatly checks its standard application path. Set `PDF_EXPORT_TIMEOUT_SECONDS` if conversions need a different time limit.

PDF conversions reuse `storage/.lo-profile/` behind a process-wide lock. To collect details from one real conversion, run `python -m app.export.pdf_export "C:\path\to\input.docx"` from the project folder and share its printed diagnostics.

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
Copy-Item .env.example .env
```

Adjust `.env` as needed. `STORAGE_DIR` defaults to `storage`; job folders are placed under `storage/jobs/` and automatically expire after `JOB_RETENTION_HOURS` (24 by default).

## Run the API

From the project folder:

```powershell
uvicorn app.main:app --reload
```

The API is available at `http://127.0.0.1:8000/api`. The static `frontend/` folder is served at `/` when it contains a non-empty `index.html`.

To check a deployed API, install the project requirements and run `.venv\Scripts\python.exe scripts\smoke_test.py https://your-service-name.onrender.com "samples\messy\sample-b-fake-headings-bold-only.docx" --outputs both`.

## Verify

```powershell
.venv\Scripts\python.exe -m pytest -q
```
