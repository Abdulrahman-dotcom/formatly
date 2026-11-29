# Resume prompt

Send this to the AI assistant whenever you start a new session, switch assistants, or the previous session ran out of context.

---

## Full version

```
We are building Formatly, a free web app that takes an uploaded Word (.docx) project write-up and returns it neatly formatted, as PDF, Word, or both. You are picking up from a previous session that ended mid-way. Do not start over and do not redo finished work.

Do this first, in order:
1. Read AGENTS.md (the rules), docs/PRD.md (what we are building), and docs/PROGRESS.md (where we stopped).
2. Run `git status` and `git log --oneline -10` to see the real state of the code.
3. Run `pytest` and note what passes and what fails.
4. If PROGRESS.md and the real code disagree, trust the code and tell me about the difference.

Then reply with:
- A summary of where we are, in at most 6 lines
- Anything half-finished or broken
- The next task you plan to do

Wait for my "go" before changing any code. After I say go:
- Work on one task at a time, within the current phase only.
- Follow every rule in AGENTS.md, especially: never change the user's wording, never overwrite the original upload, and keep templates as data files.
- Run `pytest` after each change.
- When a task works, commit with a clear message and update docs/PROGRESS.md (done, in progress, next steps, decisions, known issues).
- If you are running low on context, stop at a clean point, update docs/PROGRESS.md, commit, and tell me you are stopping.
```

---

## Short version (when the assistant already knows the project)

```
Continue Formatly. Read AGENTS.md and docs/PROGRESS.md, run git status and pytest, tell me in 5 lines where we are and what you will do next, then wait for my go.
```

---

## Before you end any session

Send this so the next session has everything it needs:

```
We are stopping for now. Finish or safely park the current change, run pytest, commit, and update docs/PROGRESS.md with: what is done, what is half-finished, the next 3 tasks, any decisions made, and any known issues. Then show me the contents of PROGRESS.md.
```
