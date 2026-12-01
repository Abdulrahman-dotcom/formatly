Continue Formatly. Read AGENTS.md and docs/PROGRESS.md first. Phases 1 to 4, 9 and 9b are finished and verified (191 tests pass at commit 3272e40 or later). We are now on PHASE 5: cover page and title page. Build only this phase.

GOAL
Let the user type a few details (title, name, matric number, department, and so on) and have Formatly build a proper cover page and title page from them, according to the template. This is the first phase that ADDS content, so it must be opt-in, and any text it removes must be reported. Everything else about the document stays word for word.

DESIGN DECISIONS (already made; do not change them)
1. Opt-in. A new setting cover_mode has two values: "keep" (the default; today's behaviour: cover lines keep their text and only the font is set) and "generate" (build the cover and title page from the details).
2. In "generate" mode the original cover lines are replaced. The detector already reports the title and the cover page lines (the lines before the first front matter or chapter heading). Remove ONLY those paragraphs, and only when every one of them is plain text (no images, fields, bookmarks, comment ranges, section breaks or tables). If any of them holds such content, do not remove anything: keep the original cover, add a warning that the cover could not be replaced safely, and still insert nothing. The removed texts must appear in the report (replaced_cover_lines) and in a warning, so the user can see exactly what was replaced.
3. Generated content comes only from the details the user typed. Never invent names, dates, degree names or institution names. A line whose placeholder has no value is left out (never printed with a blank), and each omission is listed in the warnings. If the title detail is empty, use the detected title; if there is no title at all, add a warning and generate no cover.
4. Generated paragraphs are marked so they can be recognised on a second run: give them the paragraph styles "Formatly Cover" and "Formatly Title Page" (create these styles from the template). On a second run in generate mode, delete the existing paragraphs with those styles first and rebuild them (idempotence: no duplicated cover pages). In keep mode, leave them alone.
5. Page numbering is unchanged: the cover and title pages stay in the cover section (no page number), as Phase 4 does. Do not touch the section logic except to make sure the generated pages are inside the first section and are never separated from it by a section break of their own.

TEMPLATE (data, per AGENTS.md; no hard-coded layout in Python)
Add to templates/general-academic.json, app/template_loader.py (pydantic models with validation), docs/template-spec.md and the template tests:
front_matter.cover and front_matter.title_page, each with a list "lines". Each line has: id, text (may contain placeholders such as {title}, {author}, {matric_number}, {department}, {faculty}, {institution}, {degree}, {supervisor}, {month_year}), font_size_pt, bold, italic, all_caps, alignment, space_before_pt, space_after_pt, and optional "requires" (a list of placeholder names that must have a value for the line to appear). Also cover.page_break_after true, title_page.page_break_before true, and an optional border (a simple page border with width in points, off by default).
DEFAULT CONTENT (typical for Nigerian university projects; mark as defaults to verify against school guides in docs/template-spec.md):
- Cover: {title} (16 pt, bold, all caps, centred), "BY", {author} (bold, caps), {matric_number}, then {department}: "DEPARTMENT OF {department}", {institution}, and {month_year}.
- Title page: {title}; "BY"; {author}; {matric_number}; "A PROJECT SUBMITTED TO THE DEPARTMENT OF {department}, {institution}" (requires department and institution); "IN PARTIAL FULFILMENT OF THE REQUIREMENTS FOR THE AWARD OF {degree}" (requires degree); "SUPERVISED BY: {supervisor}" (requires supervisor); {month_year}.
Placeholders are replaced with plain string substitution only (never eval or format strings with user data; escape or reject braces coming from user values).

DETAILS MODEL (app/formatting/front_matter.py)
FrontMatterDetails (pydantic v2): title, author, matric_number, department, faculty, institution, degree, supervisor, month_year; all optional strings, trimmed, collapsed whitespace, no control characters, each max 200 characters (title max 300), empty string treated as missing. month_year defaults to nothing (do not guess the date).

CODE
- app/formatting/front_matter.py: build_front_matter(document, template, details, structure) -> FrontMatterResult(counts, warnings, replaced_cover_lines). Inserts the generated paragraphs at the very start of the body (before the first remaining paragraph) using python-docx and XML, with the template's formatting applied through the two new styles (not direct run formatting, except where a line's own settings differ from its style, such as the title's font size).
- app/formatting/engine.py: format_document gains parameters cover_mode ("keep" default) and details (None default); call front_matter after headings are styled and before sections are planned (Phase 4 needs to see the new cover paragraphs). Add FormatResult counts: cover_generated (bool), cover_lines_replaced (int), and the report fields replaced_cover_lines and front_matter_omitted_lines.
- CLI: python -m app.formatting.engine <file> --template general-academic --cover generate --title "..." --author "..." --matric "..." --department "..." --faculty "..." --institution "..." --degree "..." --supervisor "..." --month-year "..."
- API (app/main.py, app/pipeline.py): POST /api/jobs accepts optional form fields cover_mode, title, author, matric_number, department, faculty, institution, degree, supervisor, month_year. Validate lengths and characters (422 with the usual error format). The report includes cover_generated, replaced_cover_lines and warnings. Update docs/API.md.
- Do not log the details values on the server (they are personal); log only the field names that were provided.

RULES
- Keep mode must behave exactly as it does today; all 191 earlier tests pass unchanged.
- No text outside the cover area may change. Compare all paragraphs after the first section break boundary word for word before and after.
- Do not touch the detector unless you find a real bug, and tell me if you do.
- Do NOT build in this phase: certification, dedication, acknowledgement or other page generation; the table of contents; reference formatting; equations or code; the web interface.
- You cannot run Python, so re-read your code against every test and rule before finishing and tell me anything you are unsure about.

TESTS (tests/test_front_matter.py; check the saved .docx with python-docx and raw XML)
- Template loads with the new cover and title_page sections; invalid ones are rejected with friendly errors (unknown placeholder name in "requires", negative size, unknown alignment).
- Details model: trimming, max lengths, control characters rejected, empty string equals missing.
- Generate on samples a, b and c with full details: first paragraphs are the cover lines in the template's order with the right text, styles "Formatly Cover" and "Formatly Title Page" exist, the cover page and title page are separated by a page break, nothing is numbered, the original title and cover lines are gone and listed in replaced_cover_lines, all later paragraphs are identical to the keep-mode output (word for word), and the section count and numbering from Phase 4 are unchanged (3 sections, first has no page number).
- Missing details: a line whose placeholder is empty is omitted and listed; no line contains "{" or "None".
- No title at all and no detail title: no cover generated, warning present.
- Unsafe cover: build a document whose title paragraph contains an image or a bookmark: nothing is removed, nothing is inserted, warning present.
- Idempotence: run generate twice on the same file with the same details (second run on the first run's output): one cover only, identical text, same paragraph count.
- Keep mode: output equals the pre-Phase-5 output (compare paragraph texts and styles for the four samples).
- API tests: POST with cover_mode=generate and details returns 201 and the report shows cover_generated true; an over-long title returns 422; a request without details behaves as before. Skip PDF parts when LibreOffice is not available, as the existing tests do.
- Brace injection: a title like "{author}" or "{0}" appears literally and is not substituted twice.

Update docs/PROGRESS.md (mark Phase 5 done, list what exists, what is deliberately not done, and the next 3 tasks for Phase 6: table of contents, list of figures, list of tables), commit with a clear message, and tell me exactly what to run to verify, including a command that generates a cover for sample b with sample details so I can open it in Word.
