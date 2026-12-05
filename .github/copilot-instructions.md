# Copilot instructions for Formatly

Formatly is a free web app that takes an uploaded Word (.docx) project write-up and returns it neatly formatted as PDF, Word, or both. Python 3.12, FastAPI, python-docx, LibreOffice for PDF.

## Always do first
1. Read AGENTS.md completely. It is the full rule set and it applies to you.
2. Read docs/PROGRESS.md (where we stopped) and, when the task names one, the prompt file in docs/prompts/.
3. Run `git status` and `git log --oneline -5` so you know the real state.

## You can run commands. Use them.
- You work inside VS Code with a terminal. Earlier sessions used another assistant that could not run Python, so older prompt files and AGENTS.md may say "you cannot run Python". Ignore that sentence: you can, and you must verify your work by running it.
- Windows PowerShell. The project environment is `.venv`. Run Python as `.venv\Scripts\python.exe`, tests as `.venv\Scripts\python.exe -m pytest -q`.
- Run the smallest relevant tests first, then the full suite before you finish (the full suite takes about 2.5 minutes; that is normal).
- Report the real numbers (passed, failed). Never say tests passed unless you ran them and saw them pass. If you could not run something, say so.

## Rules that must never be broken (details are in AGENTS.md)
- Never change, add or delete the user's text, except where a task explicitly allows it (opt-in cover page, table of contents replacement), and then report every removed line.
- Never modify the uploaded original. Work on a copy.
- Templates are data (templates/*.json). No margins, fonts or sizes hard-coded in Python.
- A real student file must never crash the formatter. Unknown or unsupported content is reported with a warning, not a raw KeyError.
- Never log document text or details typed by the user.
- No new dependencies without telling me why.
- Do not commit samples/, storage/, .env, .venv, smoke-output/ or error.txt.

## Workflow
- One phase or task at a time. Do not build ahead.
- Small commits with clear messages, after the tests pass.
- After each finished task, update docs/PROGRESS.md with: what is done, what is half-finished, the next 3 tasks, decisions made, known issues, and the real test result with the date.
- At the end of every reply, tell me exactly what I should run or open to verify.
- If you are running low on context, stop at a clean point, update docs/PROGRESS.md, commit, and tell me.

## Scope lock

Do not start architecture work, new phases or new modules that the current prompt does not ask for.
If you think one is needed, stop and ask me.
Never commit with failing tests.
Never push unless I say so.