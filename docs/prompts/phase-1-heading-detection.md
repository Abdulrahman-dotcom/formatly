# Phase 1 prompt: Heading detection

Paste everything inside the box into Codex or Copilot. Make sure AGENTS.md, docs/PRD.md and a few test files in `samples/messy/` are in place first.

```
We are building Formatly. Read AGENTS.md and docs/PRD.md first and follow every rule in AGENTS.md.

TASK: Phase 1, heading detection. Build only this phase.

GOAL
Read an uploaded .docx project write-up and work out its structure (title, front matter sections, chapters, headings, body text, figures, tables, references), even when the author never used Word's real heading styles and only used bold, bigger, or capitalised text.

FILES TO CREATE
- app/analysis/reader.py: opens a .docx with python-docx (read-only, never modify the file) and returns an ordered list of blocks (paragraphs and tables) with their text and formatting facts: style name, bold, italic, font size, alignment, whether the text is all caps, whether the paragraph is centred, paragraph length in words, and position in the document.
- app/analysis/structure.py: dataclasses for the outline (DocumentStructure, Section, Heading, Block) with a `to_dict()` method that returns JSON-friendly data.
- app/analysis/heading_detector.py: the detection logic.
- tests/test_heading_detector.py: tests.

DETECTION RULES (scored, not all-or-nothing)
Give each paragraph a heading score from 0 to 1 using signals such as:
- It uses a real Word heading style (strong signal)
- It matches patterns like "CHAPTER ONE", "CHAPTER 1", "1.0 INTRODUCTION", "1.1 Background of the Study", "1.1.1 ...", "Chapter Two: Literature Review"
- It is short (roughly under 15 words) and does not end with a full stop
- It is bold, all caps, centred, or larger than the typical body font size in this document (work out the body size from the most common size)
- It is followed by a longer body paragraph
- It is NOT inside a table and NOT part of a numbered or bulleted list item that reads like a full sentence
Assign a level (chapter = 1, section = 2, subsection = 3) from the numbering pattern first, then from font size and style.
Every detected heading must carry a confidence value (0 to 1) and the reasons it was chosen. Items under 0.6 confidence must be flagged as "uncertain".

ALSO DETECT
- Front matter by keyword (case-insensitive): Cover page, Title page, Certification, Approval, Declaration, Dedication, Acknowledgement(s), Abstract, Table of Contents, List of Figures, List of Tables, List of Abbreviations
- Back matter: References, Bibliography, Appendix/Appendices
- Figure and table captions, like "Figure 2.1: ..." and "Table 3.2: ..."
- The document title (usually on the first page, large, centred)

OUTPUT
A DocumentStructure that can be saved as JSON, plus a short human-readable report listing: how many chapters, headings per level, front matter found, back matter found, and every uncertain item with its reason.

COMMAND LINE
Make this work: `python -m app.analysis.heading_detector samples/messy/somefile.docx`
It prints the report and writes the JSON next to the file in storage/outputs/.

STRICT RULES
- Never modify the input file. Never change any text.
- Do not use any AI or network calls. The detection is rule-based.
- Use pathlib and UTF-8 everywhere (Windows).
- A corrupted, empty or non-.docx file must give a clear, friendly error, not a crash.
- Do not build formatting, templates, export, or the web interface. Those are later phases.

TESTS
- Unit tests for the number/pattern matching ("CHAPTER ONE", "1.2.3 Title", etc.) and for front matter keywords.
- Create small .docx test files programmatically inside the tests (do not depend on private files) covering: real Heading styles, fake headings (bold only), all-caps headings, centred titles, headings inside tables (should be ignored), and an empty document.
- One test that runs the detector on every file in samples/messy/ (skip it if the folder is empty) and checks that it does not crash and finds at least one heading.

DONE WHEN
- `pytest` passes
- The CLI works on at least 3 files from samples/messy/ and the reports look right when I check them
- docs/PROGRESS.md is updated and the work is committed

When finished, show me the report for one sample file and list anything you were unsure about.
```
