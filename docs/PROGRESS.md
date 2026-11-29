# PROGRESS.md: Formatly build log

The AI assistant updates this file at the end of every task and before stopping. It is the single source of truth for "where are we". Keep it short and current.

## Current status

- **Current phase:** Phase 1, Heading detection
- **Status:** Phase 1 detector refinements now exclude cover paragraphs from heading detection; tests and sample assertions are written, but Python is unavailable here.
- **Last updated:** 2026-11-30
- **Last commit:** Exclude cover content from heading detection

## Phase checklist

- [x] 1. Heading detection
- [ ] 2. Template loading (general academic template)
- [ ] 3. Styles (margins, spacing, fonts, headings)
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

## In progress

- This environment still has no Python interpreter. The user reported 52 tests passing before these sample-driven fixes; the updated suite and detector have not been executed here.

## Next steps

- Run `pytest -q` and the CLI for each file in `samples/messy/`; compare the four reports with `samples/answer-key/` and fix any remaining differences.
- Review whether the merged chapter heading representation and cover line count match the intended downstream formatting data.

## Decisions made

- Heading candidates at confidence 0.40–0.59 are excluded from heading and chapter counts and exposed separately as `needs_review` in the report and JSON.
- DOCX analysis uses python-docx and does not save or edit the source document.
- A single-component section number ending in `.0` is level 1; other one-component decimals such as `1.10` are level 2.
- Section labels match complete short paragraphs case-insensitively, with an optional trailing colon.
- Title candidates are early, short, visually prominent lines before the first chapter heading; detected title blocks are excluded from the heading list.
- Bare `1.` style list items and sentence-like prose are excluded; separate chapter markers and short bold/centered titles are merged while retaining both paragraph positions.
- Appendix labels and titled appendix variants are back matter; unnumbered headings are assigned levels by their distinct visual prominence.

## Known issues

- Latest sample-driven changes have not been executed here because the configured Python interpreter is unavailable.
- The answer-key regressions are parameterized so missing files skip individually. They assert requested counts, titles, back matter, sample B cover lines, and sample C list/prose/table traps; full report comparison still needs a local run.

## How to run

- Activate environment: `.venv\Scripts\Activate.ps1`
- Run tests: `pytest`
- Run the app: `uvicorn app.main:app --reload`
