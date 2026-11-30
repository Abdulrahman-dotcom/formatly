# PROGRESS.md: Formatly build log

The AI assistant updates this file at the end of every task and before stopping. It is the single source of truth for project status.

## Current status

- **Current phase:** Phase 3, Styles (follow-up validation fixes)
- **Status:** Phase 3 styling and copy-based DOCX formatting are in follow-up fixes for Word rendering. The body font test now puts a chapter heading and body text before the centered paragraph so it cannot be selected as the title; a separate test covers the title font exception. Python tests were not run here because Python is unavailable. Phase 4 has not started.
- **Last updated:** 2026-11-30
- **Last commit:** Correct Phase 3 body font regression fixture

## Phase checklist

- [x] 1. Heading detection
- [x] 2. Template loading (general academic template)
- [x] 3. Styles (margins, spacing, fonts, headings)
- [ ] 4. Sections and page numbering
- [ ] 5. Front matter pages
- [ ] 6. Table of contents, list of figures, list of tables
- [ ] 7. APA references (flag problems, never rewrite)
- [ ] 8. Equations and code listings
- [ ] 9. Export (Word, PDF, or both)
- [ ] 10. Web interface (phone friendly)

## Done so far

- DOCX paragraph/table reader with formatting facts: `app/analysis/reader.py`.
- JSON-ready structure records, scored heading detection and CLI report: `app/analysis/structure.py`, `app/analysis/heading_detector.py`.
- Synthetic-document tests cover heading signals, numbering edge cases, section keyword variants, title detection, captions, table exclusions, bad inputs, and the four answer-key sample summaries: `tests/test_heading_detector.py`.
- Pydantic v2 template models, validated loading/listing, friendly errors, and CLI summary: `app/template_loader.py`.
- Single v1 template data file: `templates/general-academic.json`; the three obsolete empty template placeholders were removed.
- Template fields, units, allowed values, constraints, and verification note: `docs/template-spec.md`.
- Template loading tests for defaults, listing, invalid inputs, round-trip validation, and CLI behavior: `tests/test_template_loader.py`.
- Template-driven page geometry and Normal, Heading 1–3, and Caption styles with East Asian font settings: `app/formatting/styles.py`.
- Copy-based formatting API and CLI: `app/formatting/engine.py`. It detects structure, restyles headings/body/captions/tables, preserves originals and text, reports warnings, and supports safe split-chapter merging.
- Table cell spacing/indent values are template data under `tables` in the schema and general academic JSON.
- Formatting tests cover all four samples (skipping each missing file), source hash preservation, text checks, styles, section geometry, table settings, emphasis preservation, image retention, errors, CLI output, and idempotence: `tests/test_formatting.py`.

## In progress

- Python is unavailable in this environment; Phase 3 tests and sample formatting have not been run. Static review and `git diff --check` were completed.

## Next steps

- Phase 4 task 1: split existing sections at the front matter/main body boundary without changing paragraph text.
- Phase 4 task 2: apply roman page numbering to front matter, Arabic numbering starting at the template value for the body, and hide the cover number.
- Phase 4 task 3: add tests for section breaks and numbering across sample documents.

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

## Known issues

- Phase 3 tests and CLI have not been executed here because the configured Python interpreter is unavailable.
- The follow-up font XML and page-size tolerance tests have not been executed here; run the full test suite locally.
- Word visual appearance after these XML changes has not been inspected in this environment; review the newly formatted output in Word locally.
- The user reported that the body font regression fixture was being selected as the document title after commit `ae7380a`; the fixture now establishes a chapter/body context and is awaiting local pytest verification.
- The general academic template's defaults remain unverified against real school format guides.
- Sample answer-key regressions cover all four detector results; full detector reports and actual formatted sample outputs still need local execution.
- Headings detected by Phase 1 are counted separately from front/back matter, although front/back section labels are assigned Heading 1 styles during Phase 3.

## How to run

- Activate environment: `.venv\Scripts\Activate.ps1`
- Run tests: `.venv\Scripts\python.exe -m pytest -q`
- Format a copy: `.venv\Scripts\python.exe -m app.formatting.engine "samples/messy/sample-b-fake-headings-bold-only.docx" --template general-academic`
- Run the app: `uvicorn app.main:app --reload`
