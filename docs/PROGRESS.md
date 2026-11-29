# PROGRESS.md: Formatly build log

The AI assistant updates this file at the end of every task and before stopping. It is the single source of truth for "where are we". Keep it short and current.

## Current status

- **Current phase:** Phase 1, Heading detection
- **Status:** Not started
- **Last updated:** (date and time)
- **Last commit:** (short message)

## Phase checklist

- [ ] 1. Heading detection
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

(List what works, one line each, with the file names.)

## In progress

(What was being worked on, which files are half done, what is broken right now.)

## Next steps

(The next 3 concrete tasks, in order.)

## Decisions made

(Any choice made along the way and why, for example a library chosen or a rule adopted.)

## Known issues

(Bugs, edge cases, files in `samples/` that fail.)

## How to run

- Activate environment: `.venv\Scripts\Activate.ps1`
- Run tests: `pytest`
- Run the app: `uvicorn app.main:app --reload`
