# AGENTS.md: Formatly

Instructions for the AI coding assistant (Codex, Copilot, or similar). Read this file and `docs/PRD.md` before making any change.

## What Formatly is

A free web app. A student or presenter uploads a Word (.docx) project write-up, picks a template, and downloads a neatly formatted, print-ready PDF, Word file, or both. It is strictly **upload, format, download**. There is no text editing inside the app.

## Rules you must always follow

1. **Never change the user's wording.** Only presentation changes: margins, spacing, fonts, headings, page numbers, front matter layout. If an element cannot be safely reformatted, leave it unchanged and flag it in the report.
2. **Never modify or overwrite the uploaded original.** Always work on a copy.
3. **Templates are data, not code.** Every template lives in `templates/*.json`. Do not hard-code margins, fonts, or spacing in Python. Adding a template must never require a code change.
4. **Keep each step small and testable.** Build one phase at a time (see below). Do not build ahead of the current phase.
5. **Write a test for every feature**, using the files in `samples/`. Run `pytest` before saying a task is done.
6. **Handle bad input gracefully.** Corrupted, empty, password-protected, or non-.docx files must give a clear error, never a crash.
7. **Delete temporary files.** Uploads and outputs in `storage/` are removed automatically after 24 hours.
8. **Never commit** `.env`, `storage/`, or `samples/`. Sample files are other people's work.
9. **Windows first.** The developer works on Windows with PowerShell. Use `pathlib` for paths, force UTF-8 when reading and writing text files, and avoid shell-specific commands in code.
10. **Ask before adding a dependency.** Prefer what is already in `requirements.txt`.
11. **Keep the log current.** After every completed task, update `docs/PROGRESS.md` and commit to Git. If you are running low on context, stop at a clean point, update `docs/PROGRESS.md`, and tell me.

## Tech stack

- Python 3.11+
- FastAPI and Uvicorn for the backend
- `python-docx` to read and restyle .docx files
- LibreOffice (headless, `soffice`) to convert Word to PDF
- Plain HTML, CSS and JavaScript in `frontend/` (no framework)
- `pytest` for tests

## Project layout

- `app/analysis/`: reads the upload and detects structure (title, chapters, headings, figures, tables, references). `heading_detector.py` is the most important file.
- `app/formatting/`: applies a template (styles, sections and page numbers, front matter, table of contents)
- `app/export/`: writes the Word and PDF outputs
- `app/template_loader.py`: loads and validates `templates/*.json`
- `templates/`: one JSON file per template
- `frontend/`: upload, template choice, review, download screens
- `tests/`: automated tests
- `docs/`: PRD, build plan, template spec

## Build phases (do them in order)

1. **Heading detection:** read a .docx and detect title, chapters, and headings (levels 1 to 3), even when the user only used bold or larger text. Output a structure report. Test on `samples/messy/`.
2. **Template loading:** define the template JSON format and load the general academic template.
3. **Styles:** apply margins, line spacing, font, and heading styles from the template.
4. **Sections and page numbering:** roman numerals for front matter, Arabic for the body, no number on the cover.
5. **Front matter:** cover, title, certification, approval, and acknowledgement pages from user-entered details.
6. **Table of contents, list of figures, list of tables.**
7. **References:** APA hanging indents. Flag problems; never rewrite entries.
8. **Equations and code listings:** keep intact and format consistently.
9. **Export:** Word and PDF, or both.
10. **Web interface:** upload, template choice, review, download, working well on a phone.

## Definition of done for any task

- The feature works on at least three files from `samples/messy/`
- Tests pass
- The original content is unchanged (compare the text before and after)
- The output opens correctly in Word and as a PDF
- The change is committed to Git with a clear message
