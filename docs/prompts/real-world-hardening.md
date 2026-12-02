Continue Formatly. Read AGENTS.md, .github/copilot-instructions.md and docs/PROGRESS.md first. Phases 1 to 5, 9 and 9b are finished (201 tests pass at the latest verified commit). You can run commands in the terminal, so verify everything you change.

TASK: REAL-WORLD DOCUMENT HARDENING (part A: missing styles; part B: better failure visibility and a diagnose tool). Do part A first, commit, then part B, commit. Do not start Phase 6.

BACKGROUND
A real student document crashes the formatter, locally and on the live server:
  engine.py, format_document -> apply_template_styles(document, template)
  styles.py line ~153: style = styles[style_name]
  python-docx KeyError: "no style with name 'Heading 2'"
Cause: Word only writes the styles a document actually uses, so built-in styles such as Heading 2 are missing from styles.xml in many real documents. Our test documents came from python-docx's default template, which defines all of them, so no test caught it. The document is samples/messy/Olanrewaju Fatiah report_072924.docx (keep it out of Git; samples/ is ignored). Treat it as your real-world test file, together with the four generated samples.

PART A: MISSING STYLES
1. Add a helper in app/formatting/styles.py: ensure_style(document, name, style_type=PARAGRAPH, base="Normal", next_style=None, outline_level=None) that returns the existing style or creates it. Create built-in names the way Word expects (check how the installed python-docx maps names such as "Heading 1" and "Caption" in add_style and tell me what you found). New styles: based on Normal, next style Normal for headings, quick style, sensible UI priority, and w:outlineLvl 0, 1, 2 for Heading 1 to 3 so the navigation pane and a table of contents work. Never delete an existing style; update it.
2. Search the whole app/ folder for every place that looks a style up or assigns one: `styles[`, `.style =`, `style=`, `get_by_id`, `add_style`, and strings such as "Heading", "Caption", "Normal", "Title", "Table Grid", "List". Route all of them through ensure_style or a safe lookup that never raises KeyError. Include styles that Phase 5 defines by name ("Formatly Cover", "Formatly Title Page"). Tell me how many places you changed.
3. Reading a paragraph whose style id is not defined in styles.xml must never crash the detector or the formatter.
4. Also check, by running it, that the real document passes the detector and the formatter after the fix. If it fails on something else, fix that too (same principle: handle or report, never crash) and tell me what it was. Keep going until `format_document` succeeds on it or you can explain why it cannot.
5. Tests (new file tests/test_real_world_documents.py; build documents with python-docx and edit styles.xml with lxml):
   - remove the definitions of Heading 1, Heading 2, Heading 3 and Caption from a generated sample (keep Normal): format_document succeeds, headings get the right styles, text unchanged, detector counts unchanged;
   - a document whose styles part holds only Normal;
   - a paragraph that references a style id that does not exist;
   - Heading 2 exists, based on a custom style, with theme fonts and colour: the output has template fonts and black headings;
   - latent styles only (lsdException entries without definitions);
   - the same removed-styles file through the API (POST /api/jobs, outputs=docx) returns 201;
   - if the real document exists in samples/messy, a test that formats it and compares all paragraph text before and after (skip when missing).
6. Run the full suite. Commit: "Handle missing built-in styles in real documents". Update docs/PROGRESS.md.

PART B: FAILURE VISIBILITY AND DIAGNOSE TOOL
1. Stage wrapper. Wrap each stage in app/pipeline.py and app/formatting/engine.py (read, detect, format, front_matter, sections, pdf) so any unexpected exception becomes a FormatError carrying the stage name. The API still returns the friendly message, now with a safe "stage" and a "reference" equal to the job id. The server logs, on the server only, the job id, stage, exception class, message and full traceback, and the file size. Never log document text, the uploaded file name, or details typed for the cover.
2. Diagnose command: python -m app.diagnose <path to a .docx> --template general-academic. It runs each stage separately (open with python-docx, structure detection, formatting, sections, PDF export when LibreOffice is available), times each one, prints OK or the exception class, message and traceback for the stage that failed, and continues to later stages that do not depend on it. It writes outputs only to a temporary folder and never modifies the input. At the end it prints a one-line summary per stage and a list of unusual content found in the document: counts of images, tables, text boxes, content controls, comments, tracked changes, fields, existing section breaks, equations, footnotes and missing built-in styles.
3. Tests: a corrupted file, a normal sample, a fake stage that raises (check the friendly error carries stage and reference, the log has no document text, and the diagnose summary names the failing stage). All earlier tests pass.
4. Run the full suite. Commit: "Add stage errors and diagnose command". Update docs/PROGRESS.md.

AT THE END tell me:
- the real pytest result (passed, failed);
- the output of `.venv\Scripts\python.exe -m app.diagnose "samples\messy\Olanrewaju Fatiah report_072924.docx"` (the stage lines and the unusual content list);
- what to open in Word to compare the formatted real document with the original, and what to check.
