# PROGRESS.md: Formatly build log

The AI assistant updates this file at the end of every task and before stopping. It is the single source of truth for "where are we". Keep it short and current.

## Current status

- **Current phase:** Phase 1, Heading detection
- **Status:** Implemented; automated checks are pending because no Python interpreter is installed in the workspace environment.
- **Last updated:** 2026-11-29
- **Last commit:** `9361eed` — Implement Phase 1 heading detection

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
- Synthetic-document tests for heading signals, sections, captions, table exclusions, empty and invalid files: `tests/test_heading_detector.py`.

## In progress

- Python test execution is blocked: the workspace `.venv` points to a removed Python 3.12 install and `py -0p` reports no installed interpreters.

## Next steps

- Run `pytest` after installing/restoring Python 3.11+ and project dependencies.
- Run the CLI on at least three supplied `samples/messy/*.docx` files when available (the folder currently only has `.gitkeep`).
- Review confidence thresholds against real documents and adjust based on observed output.

## Decisions made

- Heading candidates at confidence 0.40–0.59 are retained and marked uncertain so the review report can expose borderline detections.
- DOCX analysis uses python-docx and does not save or edit the source document.

## Known issues

- No `.docx` test samples are currently present; sample corpus test skips when empty.
- Tests and CLI have not been executed because no Python interpreter is available.

## How to run

- Activate environment: `.venv\Scripts\Activate.ps1`
- Run tests: `pytest`
- Run the app: `uvicorn app.main:app --reload`
