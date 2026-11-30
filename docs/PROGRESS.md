# PROGRESS.md: Formatly build log

The AI assistant updates this file at the end of every task and before stopping. It is the single source of truth for "where are we". Keep it short and current.

## Current status

- **Current phase:** Phase 3, Styles
- **Status:** Phase 2 template loading is implemented: one validated JSON template, Pydantic v2 models, friendly loader errors, listing, CLI summary, documentation, and tests. Default values still need comparison with real school format guides.
- **Last updated:** 2026-11-30
- **Last commit:** Complete Phase 2 template loading

## Phase checklist

- [x] 1. Heading detection
- [x] 2. Template loading (general academic template)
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
- Pydantic v2 template models, validated loading/listing, friendly errors, and CLI summary: `app/template_loader.py`.
- Single v1 template data file: `templates/general-academic.json`; the three obsolete empty template placeholders were removed.
- Template fields, units, allowed values, constraints, and verification note: `docs/template-spec.md`.
- Template loading tests for defaults, listing, invalid inputs, round-trip validation, and CLI behavior: `tests/test_template_loader.py`.

## In progress

- Python remains unavailable here; Phase 2 tests have not been executed in this environment.

## Next steps

- Phase 3 task 1: apply template page margins from `margins_cm` without hard-coded layout values.
- Phase 3 task 2: apply body font, size, alignment, spacing, and first-line indent from the template.
- Phase 3 task 3: apply level 1–3 heading styles from the template; leave sections, page numbering, and front matter for their later phases.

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
- Phase 2 template values are data; the loader validates them but does not apply formatting. Values in the general template are defaults to verify against school format guides.

## Known issues

- Phase 2 tests and CLI have not been executed here because the configured Python interpreter is unavailable.
- General academic template defaults remain unverified against real school format guides.
- The answer-key regressions are parameterized so missing files skip individually. They assert requested counts, titles, back matter, sample B cover lines, and sample C list/prose/table traps; full report comparison still needs a local run.

## How to run

- Activate environment: `.venv\Scripts\Activate.ps1`
- Run tests: `pytest`
- Run the app: `uvicorn app.main:app --reload`
