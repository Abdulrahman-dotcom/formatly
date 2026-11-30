# PROGRESS.md: Formatly build log

The AI assistant updates this file at the end of every task and before stopping. It is the single source of truth for "where are we". Keep it short and current.

## Current status

- **Current phase:** Phase 1, Heading detection
- **Status:** Chapter-aware levels, narrower chapter merging, anchored cover exclusion, CLI diagnostics, and heading-signal confidence fixes are committed; local rerun is pending.
- **Last updated:** 2026-11-30
- **Last commit:** Promote short bold and all-caps heading labels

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

- Python remains unavailable here. The user reported 2 failures and 72 passes on the latest run; sample A, B, C, and D summary counts matched. The two failures were short bold/all-caps headings below the confidence threshold and are addressed in this change.

## Next steps

- Rerun `pytest -q` to confirm the two confidence fixes. Then run the CLI with and without `--list` for the synthetic detector cases and all four files in `samples/messy/`.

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
- Short bold labels and short all-caps labels without sentence punctuation meet the heading confidence threshold; full sentences do not receive this promotion.

## Known issues

- Latest confidence changes have not been executed here because the configured Python interpreter is unavailable.
- The answer-key regressions are parameterized so missing files skip individually. They assert requested counts, titles, back matter, sample B cover lines, and sample C list/prose/table traps; full report comparison still needs a local run.

## How to run

- Activate environment: `.venv\Scripts\Activate.ps1`
- Run tests: `pytest`
- Run the app: `uvicorn app.main:app --reload`
