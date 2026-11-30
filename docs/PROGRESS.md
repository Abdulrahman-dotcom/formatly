# PROGRESS.md: Formatly build log

The AI assistant updates this file at the end of every task and before stopping. It is the single source of truth for project status.

## Current status

- **Current phase:** Phase 4, sections and page numbering (test assertion corrections)
- **Status:** Phase 4 implementation is complete. The user reported 6 failures and 149 passes after commit `610f2d8`; review found the reported failures were caused by three incorrect test assumptions. The tests now use centimetres-to-twips conversion, treat Word breaks/tabs as whitespace for exact token comparison, and account for real Heading 1 styles counting as chapters in sample D. An XML section-range regression checks sample D's cover, Abstract, and main-body regions, including chapter count equalling level 1 count. Python is unavailable here, so the updated tests and full suite still need a local run. Phase 5 has not started.
- **Last updated:** 2026-12-01
- **Last commit:** Add sample D section range regression

## Phase checklist

- [x] 1. Heading detection
- [x] 2. Template loading (general academic template)
- [x] 3. Styles (margins, spacing, fonts, headings)
- [x] 4. Sections and page numbering (implementation complete; local test run pending)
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
- Phase 3b detects redundant manual page breaks after heading styling, removes safe break-only paragraphs or only the trailing break from protected/text paragraphs, counts removals, and reports a warning: `app/formatting/engine.py`.
- Phase 3b tests cover typed and untyped breaks, empty gaps, split text paragraphs, Heading 2/body/caption/table preservation, section/bookmark/comment paragraphs, table breaks, sample B/C, and idempotence: `tests/test_formatting.py`.
- Phase 4 replaces source section breaks with detector-driven cover, front matter, and main body sections, applies page-number formats and starts from template values, creates independent footer parts, preserves existing header content, and reports section counts/numbering: `app/formatting/sections.py`, `app/formatting/engine.py`.
- Phase 4 XML tests cover samples A–D, page fields, section geometry, section boundaries, footer independence, text/detector-count preservation, idempotence, missing section anchors, existing sections/footers, cover numbering, and top/bottom positions: `tests/test_sections.py`.
- Phase 4 sample tests use `cm / 2.54 * 1440` for Word twips and tokenize `w:br`, `w:cr`, and `w:tab` as whitespace; detector comparisons account for sample D's newly styled Heading 1 paragraphs being classified as chapters. XML section-range checks cover sample D's title/cover, Abstract, and main-body paragraphs: `tests/test_sections.py`.
- The template loader accepts lower- and upper-letter page-number formats in addition to roman and decimal formats.
- Deliberately not included in Phase 4: generated cover/title/certification pages, tables of contents or figure/table lists, reference formatting, equations/code, export, and web interface.

## In progress

- Python is unavailable in this environment; Phase 4 tests and the full test suite have not been run. Static review and `git diff --check` are the available checks.

## Next steps

- Phase 5 task 1: create the cover page from supplied title/name/department/date details.
- Phase 5 task 2: create the title page and certification page from supplied details, preserving all existing document wording.
- Phase 5 task 3: add the remaining front matter pages (approval, dedication, acknowledgements, and abstract handling) from template order and user-provided details.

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

## Known issues

- The updated Phase 4 tests and full regression suite have not been executed here because Python is unavailable; run the full suite locally.
- Word rendering of section boundaries and page fields has not been inspected in this environment; review the formatted samples in Word locally.
- The template loader previously rejected `lower-letter` and `upper-letter` page-number formats even though Phase 4 requires Word lowerLetter/upperLetter formats; those enum values are now accepted.
- The general academic template's defaults remain unverified against real school format guides.
- Sample answer-key regressions cover all four detector results; full detector reports and actual formatted sample outputs still need local execution.
- Headings detected by Phase 1 are counted separately from front/back matter, although front/back section labels are assigned Heading 1 styles during Phase 3.

## How to run

- Activate environment: `.venv\Scripts\Activate.ps1`
- Run tests: `.venv\Scripts\python.exe -m pytest -q`
- Format a copy: `.venv\Scripts\python.exe -m app.formatting.engine "samples/messy/sample-b-fake-headings-bold-only.docx" --template general-academic`
- Run the app: `uvicorn app.main:app --reload`
