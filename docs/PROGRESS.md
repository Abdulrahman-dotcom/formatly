# Formatly project status

## Current status

- The application formats uploaded DOCX files into Word and/or PDF. The original upload is preserved; wording is not intentionally rewritten.
- Product scope is phases 1-10 below. The universal formatting engine is not declared complete or production-perfect.
- Phase 6 (contents and generated lists) was verified with tests and a real LibreOffice run: 253 passed, 0 failed on 2026-12-04.
- The most recent full suite for the current reliability work: 257 passed, 0 failed on 2026-12-05; one Starlette/httpx deprecation warning.
- The real benchmark report has 5 chapters. The verified benchmark was 56 pages before formatting and 48 after, with 0 blank pages, 0 empty headings, and 0 cover headings.
- Phase 9 deployment was smoke-tested at https://formatly-api.onrender.com.
- PDF failure leaves the DOCX available. `RELEASE_GATE=integrity` blocks only integrity failures; layout and PDF-quality findings are warnings.
- Automatic original-PDF comparison is off by default. `app.diagnose` still attempts it when LibreOffice is available. The optional-work budget defaults to 120 seconds.
- Changes in this task are committed as `3001b99` and `ada0dac`. No push was made.

## Phase checklist

1. **Heading detection** — implemented for titles, chapters, headings, captions, and ambiguous structures; tested against supplied samples.
2. **Template loading** — JSON templates are validated and drive supported formatting values.
3. **Styles** — body, headings, captions, tables, references, code, and equations use template settings. Formatting works on a copy.
4. **Sections and page numbering** — cover/front/body section planning and page-number formats are implemented and covered by tests.
5. **Front matter** — opt-in cover and title-page generation is available; keep-existing-content remains the default.
6. **Contents and generated lists** — generated TOC/list fields, typed-list replacement, page-number passes, and last-pass PDF reuse are verified.
7. **References** — template-driven APA presentation is applied; reference wording is not rewritten.
8. **Equations and code listings** — supported equations are aligned and identified code listings use template typography; their wording/content is preserved.
9. **Export and production reliability** — DOCX/PDF export, integrity checks, advisory layout/PDF checks, conversion accounting, optional comparison, and time-budget fallback are implemented. The deployed API is smoke-tested at the URL above.
10. **Web interface** — backend upload/download endpoints exist; the front end still needs implementation and review.

## Extra work, not on the v1 list

- `app/analysis/document_model.py` inventories DOCX structure and relationships with stable identities. It is read-only and is not connected to the live formatting pipeline or `app.diagnose`.
- `app/quality.py` checks original/output integrity on the live pipeline. `RELEASE_GATE=off` disables blocking, not the integrity report.
- `app/layout_quality.py` runs on the live pipeline and reports layout findings as warnings; it does not block delivery.
- Heading hierarchy normalization, table-row `cantSplit` protection, and the APA/code/equation consumers run through the formatting engine. No setting currently disables these consumers.

## How to run and verify

- Full suite: `.venv\Scripts\python.exe -m pytest -q`
- TOC regressions: `.venv\Scripts\python.exe -m pytest -q tests\test_toc.py`
- Pipeline/config regressions: `.venv\Scripts\python.exe -m pytest -q tests\test_pipeline.py tests\test_deploy_config.py`
- Diagnose without overwriting the input: `.venv\Scripts\python.exe -m app.diagnose "samples\messy\Olanrewaju Fatiah report_072924.docx" --template general-academic`
- Start the API: `.venv\Scripts\python.exe -m uvicorn app.main:app --reload`
- The job report includes `conversions`, `step_seconds`, `pdf_status`, PDF-quality status, and warnings.

## Known issues

- The benchmark and other representative outputs still need visual review in Microsoft Word; automated checks are not proof of print-ready layout.
- The benchmark measurement on 2026-12-05 used 2 LibreOffice conversions, computed TOC page numbers, reused the final TOC-pass PDF, and produced a 48-page PDF. Original-page comparison was disabled for that run.
- PDF visual differences between LibreOffice and Microsoft Word remain possible. Unsupported Word objects are inventoried or warned about, not guaranteed to render identically.
- The document model is not yet a consumer of formatting decisions. The front end, live benchmark acceptance, and broader cross-document visual corpus remain incomplete.

## Next 3 tasks

1. Visually check the formatted benchmark in Word, especially the cover, certification, contents, and chapter openings.
2. Push and live-test the benchmark after explicit authorization.
3. Implement and verify the front end.

## Short history

- `acb642c` recorded the initial universal-engine architecture audit.
- `e8399b9`, `09baf79`, `51c20f8`, and `2746fb2` added the read-only model, template consumers, integrity checks, and layout checks.
- `29998a5` fixed typed TOC detection, idempotent rebuilding, caption checks, and LibreOffice TOC PDF generation.
- `3001b99` restored graceful DOCX delivery after PDF failure and made the release gate integrity-only.
- `ada0dac` added conversion/timing reports, optional original-PDF comparison, and the optional-work time budget.
