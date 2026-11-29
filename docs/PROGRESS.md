# PROGRESS.md: Formatly build log

The AI assistant updates this file at the end of every task and before stopping. It is the single source of truth for "where are we". Keep it short and current.

## Current status

- **Current phase:** Phase 1, Heading detection
- **Status:** Phase 1 implemented; detector fixes and regression tests added, awaiting the user's pytest rerun.
- **Last updated:** 2026-11-29
- **Last commit:** Fix Phase 1 heading detection regressions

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
- Synthetic-document tests cover heading signals, numbering edge cases, section keyword variants, title detection, captions, table exclusions, and invalid/empty files: `tests/test_heading_detector.py`.

## In progress

- This environment still has no Python interpreter. The user reported 6 passed, 3 failed, 1 skipped before these fixes; rerun requested after commit.

## Next steps

- User to rerun pytest and share results; address any remaining failures.
- Run the CLI on at least three supplied `samples/messy/*.docx` files when available (the folder currently only has `.gitkeep`).
- Review confidence thresholds against real documents and adjust based on observed output.

## Decisions made

- Heading candidates at confidence 0.40–0.59 are retained and marked uncertain so the review report can expose borderline detections.
- DOCX analysis uses python-docx and does not save or edit the source document.
- A single-component section number ending in `.0` is level 1; other one-component decimals such as `1.10` are level 2.
- Section labels match complete short paragraphs case-insensitively, with an optional trailing colon.
- Title candidates are early, short, visually prominent lines before the first chapter heading; detected title blocks are excluded from the heading list.

## Known issues

- No `.docx` test samples are currently present; sample corpus test skips when empty.
- Latest changes have not been executed here because no Python interpreter is available.

## How to run

- Activate environment: `.venv\Scripts\Activate.ps1`
- Run tests: `pytest`
- Run the app: `uvicorn app.main:app --reload`
