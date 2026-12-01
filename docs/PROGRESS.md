# PROGRESS.md: Formatly build log

The AI assistant updates this file at the end of every task and before stopping. It is the single source of truth for project status.

## Current status

- **Current phase:** Phase 6, table of contents and lists
- **Status:** Phases 3, 3b (redundant page break removal), and 4 (sections and page numbering) are closed. The user verified on December 1, 2026 that Phase 4's full suite passed (`pytest -q`: 156 passed, 0 failed) and visually checked sample B's section numbering in Word. Phase 9 (export and API) is finished and user-verified at commit `2c6e889`: `pytest -q` reported 184 passed, 0 failed. On Windows, a fresh-profile diagnostic converted formatted sample B to a 172,462-byte, 15-page PDF in 27 seconds. With `outputs=both`, API processing took 18.84 seconds for the first sample B job and 5.86 seconds for the second; both returned DOCX and PDF, demonstrating persistent LibreOffice profile reuse. LibreOffice is at `C:\Program Files\LibreOffice\program\soffice.exe`, configured through `SOFFICE_PATH`. Phase 9b is implemented and statically reviewed: Docker packaging, Render free Blueprint, deployment guide, API hosting adjustments, and smoke test are present. Python and Docker were not run in this workspace; local test/deployment verification remains for the user. The project is pushed to the public GitHub repository `https://github.com/Abdulrahman-dotcom/formatly`, branch `master`. The Phase 9 and Phase 4 test/runtime results above were supplied and verified by the user.
- **Last updated:** 2026-12-01
- **Last commit:** Add opt-in cover and title page generation (`c5156ce`)

## Phase checklist

- [x] 1. Heading detection
- [x] 2. Template loading (general academic template)
- [x] 3. Styles (margins, spacing, fonts, headings)
- [x] 4. Sections and page numbering (user verified complete; full suite 156 passed, 0 failed on 2026-12-01)
- [x] 5. Front matter pages (opt-in cover and title page generation implemented; local Python verification is pending)
- [ ] 6. Table of contents, list of figures, list of tables
- [ ] 7. APA references (flag problems, never rewrite)
- [ ] 8. Equations and code listings
- [x] 9. Export and API (finished; user verified 184 passed, 0 failed on 2026-12-01)
- [x] 9b. Docker packaging and free Render deployment (implementation complete; static review only)
- [ ] 10. Web interface (phone friendly)

## Done so far

- Phase 5 adds opt-in `cover_mode=generate` while keeping `keep` as the default. Template-driven cover and title-page lines live in `templates/general-academic.json`, with Pydantic validation in `app/template_loader.py`. `FrontMatterDetails` validates and normalizes user details; generated paragraphs use `Formatly Cover` and `Formatly Title Page` styles and can be rebuilt on repeat runs. Safe detected cover text is removed and listed in the report and warning; protected cover content is retained with a warning. Missing details omit and report affected lines. The engine CLI, pipeline, API form validation, privacy-safe field-name logging, API docs, template spec, and tests are updated.
- Phase 5 deliberately does not generate certification, dedication, acknowledgements, contents/lists, reference formatting, equations/code, or a web interface. The general academic front matter defaults still need comparison with school guides.
- Phase 5 implementation was statically reviewed only because the phase prompt prohibits running Python. Run the verification commands under “How to run” before relying on the feature.

- DOCX paragraph/table reader with formatting facts: `app/analysis/reader.py`.
- JSON-ready structure records, scored heading detection and CLI report: `app/analysis/structure.py`, `app/analysis/heading_detector.py`.
- Synthetic-document tests cover heading signals, numbering edge cases, section keyword variants, title detection, captions, table exclusions, bad inputs, and the four answer-key sample summaries: `tests/test_heading_detector.py`.
- Pydantic v2 template models, validated loading/listing, friendly errors, and CLI summary: `app/template_loader.py`.
- Single v1 template data file: `templates/general-academic.json`; the three obsolete empty template placeholders were removed.
- Template fields, units, allowed values, constraints, and verification note: `docs/template-spec.md`.
- Template loading tests for defaults, listing, invalid inputs, round-trip validation, and CLI behavior: `tests/test_template_loader.py`.
- Template-driven page geometry and Normal, Heading 1–3, and Caption styles with East Asian font settings: `app/formatting/styles.py`.
- Chapter headings now receive `headings.level_1.page_break_before` directly from template data after source paragraph formatting is cleared. The first main-body chapter keeps a direct false value because its `nextPage` section break already starts it on a fresh page. A sample B regression checks chapter page starts, that boundary behavior, unchanged output text, and an unchanged source hash: `app/formatting/engine.py`, `tests/test_formatting.py`.
- Copy-based formatting API and CLI: `app/formatting/engine.py`. It detects structure, restyles headings/body/captions/tables, preserves originals and text, reports warnings, and supports safe split-chapter merging.
- Table cell spacing/indent values are template data under `tables` in the schema and general academic JSON.
- Formatting tests cover all four samples (skipping each missing file), source hash preservation, text checks, styles, section geometry, table settings, emphasis preservation, image retention, errors, CLI output, and idempotence: `tests/test_formatting.py`.
- Phase 3b detects redundant manual page breaks after heading styling, removes safe break-only paragraphs or only the trailing break from protected/text paragraphs, counts removals, and reports a warning: `app/formatting/engine.py`.
- Phase 3b tests cover typed and untyped breaks, empty gaps, split text paragraphs, Heading 2/body/caption/table preservation, section/bookmark/comment paragraphs, table breaks, sample B/C, and idempotence: `tests/test_formatting.py`.
- Phase 4 replaces source section breaks with detector-driven cover, front matter, and main body sections, applies page-number formats and starts from template values, creates independent footer parts, preserves existing header content, and reports section counts/numbering: `app/formatting/sections.py`, `app/formatting/engine.py`.
- Phase 4 XML tests cover samples A–D, page fields, section geometry, section boundaries, footer independence, text/detector-count preservation, idempotence, missing section anchors, existing sections/footers, cover numbering, and top/bottom positions: `tests/test_sections.py`.
- Phase 4 sample tests use `cm / 2.54 * 1440` for Word twips and tokenize `w:br`, `w:cr`, and `w:tab` as whitespace; detector comparisons account for sample D's newly styled Heading 1 paragraphs being classified as chapters. XML section-range checks cover sample D's title/cover, Abstract, and main-body paragraphs: `tests/test_sections.py`.
- Phase 9 runs the existing detector and formatting engine, writes safe per-job Word outputs, optionally converts those outputs to PDF through a locked persistent LibreOffice profile, and returns report counts, warnings, and timing: `app/pipeline.py`, `app/export/docx_export.py`, and `app/export/pdf_export.py`.
- PDF conversion diagnostics now include exit code, timeout status, stdout/stderr tails, a redacted command line, elapsed time, output presence/size, and attempt count. `python -m app.export.pdf_export <path-to-docx>` runs a real diagnostic conversion. Conversion failures retry with a fresh profile; normal conversions reuse `storage/.lo-profile`. The job cleaner scans only `storage/jobs/` and cannot remove the shared profile.
- User verification on 2026-12-01: formatted sample B converted to a 172,462-byte, 15-page PDF in 27 seconds with a fresh profile. Two API jobs with `outputs=both` both returned DOCX and PDF; their processing times were 18.84 seconds and 5.86 seconds, respectively.
- Phase 9 adds configurable settings, UUID job storage, retention cleanup and deletion, upload validation, concurrency limiting, health/templates/jobs/download endpoints, security headers, optional CORS, and conditional static frontend hosting: `app/config.py`, `app/jobs.py`, and `app/main.py`.
- Phase 9 endpoints: `GET /api/health`, `GET /api/templates`, `POST /api/jobs`, `GET /api/jobs/{id}`, `GET /api/jobs/{id}/download/docx`, `GET /api/jobs/{id}/download/pdf`, and `DELETE /api/jobs/{id}`.
- Phase 9 API documentation, environment examples, and run instructions are in `docs/API.md`, `.env.example`, and `README.md`. `storage/jobs/` is explicitly Git-ignored.
- Phase 9b adds a non-root Python 3.12 slim Docker image with LibreOffice Writer/Core and Liberation/DejaVu fonts, small build context exclusions, a one-instance Frankfurt Render Blueprint, configurable CORS, fast memory-aware health reporting, startup job cleanup, out-of-memory PDF messaging, and a live API smoke script: `Dockerfile`, `.dockerignore`, `render.yaml`, `app/config.py`, `app/main.py`, `app/jobs.py`, `app/export/pdf_export.py`, and `scripts/smoke_test.py`.
- Phase 9b deployment steps and free-plan behavior are documented in `docs/DEPLOY.md`; `README.md` links to them. Tests for settings, CORS, health, OOM handling, startup cleanup, Blueprint YAML, and Dockerfile structure are in `tests/test_deploy_config.py`. PyYAML was added to `requirements.txt` because it was not present in the existing dependency list and the Blueprint test parses YAML.
- Render's free-plan deployment uses Frankfurt, the nearest of its currently listed regions to West Africa. Debian packages used are `libreoffice-writer` and `libreoffice-core` (with `--no-install-recommends`), plus `fonts-liberation` and `fonts-dejavu-core`.
- Deliberately not included in Phase 9b: deploying or creating the Render service, hosting the front end, adding persistent storage, and building UI features. The front end remains a separate later phase; free-plan job files are temporary.
- Phase 9b has not been run locally: this workspace cannot run Python or Docker. The user should run the full test suite and optional Docker checks listed below.
- Phase 9 export, pipeline, and API tests cover sample reports, DOCX text preservation, fake PDF conversion and errors, validation, retention, deletion, safe filenames, and parallel uploads: `tests/test_export.py`, `tests/test_pipeline.py`, and `tests/test_api.py`.
- Deliberately not included in Phase 9: generated front matter pages (Phase 5), contents/lists (Phase 6), APA reference handling (Phase 7), equations and code formatting (Phase 8), and the web interface (Phase 10). The frontend files remain empty.
- The template loader accepts lower- and upper-letter page-number formats in addition to roman and decimal formats.
- Deliberately not included in Phase 4: generated cover/title/certification pages, tables of contents or figure/table lists, reference formatting, equations/code, export, and web interface.

## In progress

- Phase 5 implementation is complete and statically reviewed. Python was not run in this workspace as directed by the phase prompt; the new tests and full suite still need to be run locally.
- Phase 9b implementation is complete and statically reviewed. Python and Docker were not run in this workspace, so run the verification commands below before deployment.

## Next steps

- Phase 6 task 1: generate a table of contents from detected headings.
- Phase 6 task 2: generate a list of figures from detected figure captions.
- Phase 6 task 3: generate a list of tables from detected table captions.

## Decisions made

- Heading candidates at confidence 0.40–0.59 are excluded from heading and chapter counts and exposed separately as `needs_review` in the report and JSON.
- DOCX analysis uses python-docx and does not save or edit the source document.
- A single-component section number ending in `.0` is level 1; other one-component decimals such as `1.10` are level 2.
- Section labels match complete short paragraphs case-insensitively, with an optional trailing colon.
- Title candidates are early, short, visually prominent lines before the first chapter heading; detected title blocks are excluded from the heading list.
- Bare `1.` style list items and sentence-like prose are excluded; separate chapter markers and short bold/centered titles are merged while retaining both paragraph positions.
- Appendix labels and titled appendix variants are back matter; unnumbered headings are assigned levels by their distinct visual prominence.
- Cover paragraphs are excluded only when a front matter or chapter anchor exists, and section-numbered paragraphs are retained as content candidates.
- With chapter headings present, unnumbered headings default to level 2; visual ranking is reserved for documents without chapter or numbered headings.
- `--list` prints per-heading confidence/reasons, cover page lines, and needs-review items while leaving the default report format unchanged.
- Short bold labels without sentence punctuation receive at least .60 confidence, rising to .65 when followed by a longer body paragraph; short all-caps labels without sentence punctuation receive at least .60. Full sentences do not receive these floors.
- Template values are data; the loader validates them and the formatting engine applies them. General template values remain defaults to verify against school guides.
- Phase 3 formats a separate output copy and leaves source content wording untouched. Unsupported inline Word content is skipped and reported.
- Font names and sizes for Normal, Heading 1–3 and Caption are explicit in style `w:rFonts`; theme font attributes are removed from those styles and docDefaults. Body and heading runs use styles for font name, size, and color; only table and cover/title runs receive direct template font settings.
- Heading line spacing is template data (1.0 for levels 1–3 by default); heading styles keep with the next paragraph and keep their own lines together. Compatibility mode is set to 15 in `word/settings.xml`.
- Body, detected heading, front/back heading, and caption run cleanup is deferred to a final XML pass after other run styling. It removes run font, size, and color elements while preserving emphasis, highlighting, vertical alignment, and hyperlink structure.
- Phase 3b removes an explicit trailing page break only when the next nonempty top-level paragraph is a Heading 1 whose template style has `page_break_before`; blank paragraph gaps may intervene. It never traverses table cells and never relies on `w:lastRenderedPageBreak`.
- Phase 4 replaces existing section-break properties and footers while retaining header references/content. It places each new `nextPage` section break in the paragraph before the boundary, removes a manual page break from that carrier, and sets a direct `page_break_before=False` on the first Heading 1 in the new section so the section break does not stack with the Heading 1 style.
- If no main body heading is detected, Phase 4 keeps one section and uses a conditional PAGE field to hide page 1 when cover lines exist; it leaves `w:titlePg` false.
- Render settings use `JOB_RETENTION_HOURS`, matching the existing configuration. An empty `ALLOWED_ORIGINS` leaves same-origin requests available; `*` is accepted only as the entire explicitly set value.

## Known issues

- Phase 4 tests and the full regression suite were verified by the user on 2026-12-01: `pytest -q` reported 156 passed, 0 failed.
- Word rendering of sample B section boundaries and page fields was inspected by the user on 2026-12-01: no cover number, front matter i–iii, Chapter One starts at 1, and no blank pages.
- The template loader previously rejected `lower-letter` and `upper-letter` page-number formats even though Phase 4 requires Word lowerLetter/upperLetter formats; those enum values are now accepted.
- The general academic template's defaults remain unverified against real school format guides.
- Detector regressions cover all four samples. The user visually inspected formatted sample B; Word rendering for the other samples has not been inspected.
- Headings detected by Phase 1 are counted separately from front/back matter, although front/back section labels are assigned Heading 1 styles during Phase 3.

## How to run

- Activate environment: `.venv\Scripts\Activate.ps1`
- Run tests: `.venv\Scripts\python.exe -m pytest -q`
- Format a copy: `.venv\Scripts\python.exe -m app.formatting.engine "samples/messy/sample-b-fake-headings-bold-only.docx" --template general-academic`
- Generate cover and title pages for sample B: `.venv\Scripts\python.exe -m app.formatting.engine "samples/messy/sample-b-fake-headings-bold-only.docx" --template general-academic --cover generate --title "Effects of Study Habits on Academic Performance" --author "Sample Student" --matric "2020/12345" --department "Computer Science" --institution "Example University" --degree "Bachelor of Science" --supervisor "Dr. Sample" --month-year "November 2026" --output "storage/outputs/sample-b-front-matter.docx"`
- Verify Phase 5 and the full project: `.venv\Scripts\python.exe -m pytest -q tests/test_front_matter.py tests/test_api.py` then `.venv\Scripts\python.exe -m pytest -q`
- Run the app: `uvicorn app.main:app --reload`
- Check a deployed API from PowerShell: `.venv\Scripts\python.exe scripts\smoke_test.py https://your-service-name.onrender.com "samples\messy\sample-b-fake-headings-bold-only.docx" --outputs both`
- Optional local container check: `docker build -t formatly .` then `docker run --rm -p 8000:8000 formatly`
- Try the API in PowerShell: `$job = curl.exe -sS -F "file=@samples/messy/sample-b-fake-headings-bold-only.docx;type=application/vnd.openxmlformats-officedocument.wordprocessingml.document" -F "template_id=general-academic" -F "outputs=both" http://127.0.0.1:8000/api/jobs | ConvertFrom-Json`; download with `Invoke-WebRequest "http://127.0.0.1:8000$($job.downloads.docx)" -OutFile .\formatted.docx` (and use `$job.downloads.pdf` when returned).
