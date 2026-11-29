# Product Requirements Document: Project Write-up Formatter

*Working title. Product owner: Abdulrahman Ismail. Status: Draft v0.2*

## 1. Overview

Project Write-up Formatter is an app that takes a student's or presenter's uploaded document and returns it neatly formatted, with consistent margins, spacing, headings, page numbering and front matter, so it is ready to be printed, bound and presented. The user picks a template (for example, an undergraduate final-year project layout), uploads their file, chooses the output format (PDF, Word, or both), and downloads the result.

## 2. Problem Statement

Finalists spend days, sometimes weeks, fixing the look of their project write-ups instead of improving the content. Typical problems:

- Inconsistent margins, line spacing and fonts across chapters
- Headings that are only bold text, not real heading styles, so the table of contents breaks
- Wrong or missing page numbering (front matter should differ from the main body)
- Cover, certification, approval and acknowledgement pages that are misaligned or inconsistent
- Figures and tables with inconsistent captions and placement
- Last-minute print shops charging for formatting, or printing a document that looks unprofessional

Most students are not confident with Word's advanced features (styles, section breaks, automatic tables of contents), so they fix things by hand and break them again with every edit.

## 3. Goals and Non-Goals

### Goals

1. Turn an uploaded write-up into a clean, print-ready document in minutes, with little or no manual effort.
2. Let the user choose a template that defines the standard. v1 launches with one general template built from requirements common to most schools, so it is accepted broadly.
3. Let the user choose the output: PDF, Word, or both.
4. Preserve the user's content exactly. The app changes presentation, never the wording.

### Non-Goals (for v1)

- Writing, rewriting, or proofreading the content
- Plagiarism checking
- Slide-deck generation
- Editing the document's text inside the app (the app only formats: upload, format, download), and real-time collaborative editing
- Supervisor review or approval workflows

## 4. Target Users

| User | Description | Main need |
|---|---|---|
| Finalist student | Final-year student submitting a project, thesis or dissertation | A write-up that meets the department's format and looks professional when printed |
| Presenter | Student or professional presenting a seminar, report or proposal | A neat, consistent document to hand out or submit |
| Print-shop / typist (secondary) | Person preparing documents on behalf of students | Fast, consistent formatting across many documents |

## 5. User Stories

- As a finalist, I want to upload my project file and pick my school's template so that my write-up follows the required format without me adjusting it by hand.
- As a finalist, I want automatic page numbering, a table of contents and lists of figures and tables so that I don't have to build them manually.
- As a presenter, I want a clean, consistent layout so that my document looks credible when printed.
- As any user, I want to preview the result before downloading so that I can confirm it looks right.
- As any user, I want to download as PDF, Word, or both so that I can print it or keep editing it.
- As any user, I want to see what the app changed or could not detect so that I can fix problems myself.

## 6. User Flow

1. **Upload.** The user uploads a document (v1: Word .docx).
2. **Choose template.** The user selects a template from a gallery with a visual preview.
3. **Fill in front matter.** The app asks for details it needs for the cover and title pages (title, name, matric number, department, supervisor, date). Optional fields can be skipped.
4. **Processing.** The app analyses the document structure and applies the template.
5. **Review.** The user sees a preview with a short report: what was detected (chapters, headings, figures, tables, references) and any issues found.
6. **Fix (optional).** The user can correct the detection, for example by marking a line as a heading or changing a heading level.
7. **Choose output.** The user picks PDF, Word, or both.
8. **Download.**

## 7. Functional Requirements

### 7.1 Upload and input

- FR-1: Accept .docx files in v1. Show a clear error for unsupported or corrupted files.
- FR-2: Support documents up to a defined size limit (target: 25 MB, with embedded images).
- FR-3: Never modify or delete the original file. Work on a copy.

### 7.2 Document analysis

- FR-4: Detect document structure: title, chapters, headings (levels 1 to 3), body text, lists, tables, figures, captions, footnotes and references.
- FR-5: Detect headings even when the user has only used bold or larger text instead of real heading styles (for example, "CHAPTER ONE", "1.1 Background of the Study").
- FR-6: Detect existing front matter (cover page, certification, dedication, acknowledgements, abstract) and tag it so it is handled separately from the main body.
- FR-7: Produce an analysis report listing what was detected and any low-confidence items.

### 7.3 Templates

- FR-8: Launch with one general academic template built from the requirements most schools share, so it is accepted broadly. Templates are data files, so more can be added without code changes.
- FR-9: Each template defines: page size, margins (including a binding margin), font and size, line spacing, paragraph spacing, heading styles, alignment, page numbering scheme, cover and title page layout, table of contents style, caption style and reference style.
- FR-10: Each template shows a visual preview before selection.
- FR-11 (v2): Allow school or department specific templates, created by the app owner or an admin.
- FR-12 (v2): Allow users to adjust selected template settings (font, spacing, margins) within allowed limits.

### 7.4 Formatting engine

- FR-13: Apply margins, line spacing, font and alignment from the template consistently across the whole document.
- FR-14: Convert detected headings into real heading styles so navigation and the table of contents work.
- FR-15: Generate a table of contents, list of figures and list of tables automatically, with correct page numbers.
- FR-16: Apply page numbering by section: roman numerals for front matter, Arabic numerals for the main body, with no number on the cover page.
- FR-17: Start each chapter on a new page when the template requires it.
- FR-18: Standardise figure and table captions and keep captions with their figure or table (no splitting across pages).
- FR-19: Avoid orphan and widow lines and headings stranded at the bottom of a page.
- FR-20: Generate the cover and title pages from the details the user entered.
- FR-21: Preserve all content, images, tables, equations and footnotes. If an element cannot be safely reformatted, leave it unchanged and flag it in the report.

### 7.5 Preview and correction

- FR-22: Show a page-by-page preview of the formatted result.
- FR-23: Show a report of detected structure and flagged issues.
- FR-24: Let the user correct heading detection (promote, demote, or change an item's type) and re-run formatting.

### 7.6 Output and export

- FR-25: Let the user choose PDF, Word (.docx), or both.
- FR-26: The PDF must be print-ready (embedded fonts, correct page size, and images at suitable resolution).
- FR-27: The Word output must keep real styles, an automatic table of contents and sections, so the user can keep editing without breaking the layout.
- FR-28: Name output files sensibly (for example, the project title plus the template name).

### 7.7 Accounts and storage (v1: minimal)

- FR-29: Allow use without registration for a single document, or with simple sign-in to save history.
- FR-30: Delete uploaded and generated files automatically after a short retention period (target: 24 hours for guests; user-controlled for signed-in users).

### 7.8 Citations, equations and code

- FR-31: Apply APA (7th edition) formatting to the reference list: hanging indents, consistent spacing and a clean layout. APA is the only citation style in v1.
- FR-32: Flag reference entries that are out of alphabetical order or missing key parts (author, year, title), and in-text citations with no matching reference. Flag them only; never rewrite the user's entries.
- FR-33: Keep equations intact and align them consistently, centred and with numbering where the document already uses it.
- FR-34: Keep code listings in a monospaced font with indentation preserved, and avoid splitting them awkwardly across pages.

## 8. Non-Functional Requirements

- **Performance:** a typical 60 to 100 page document processed in under 60 seconds.
- **Reliability:** failed processing must never lose the user's upload; the user can retry.
- **Accessibility from phones:** the whole flow, including upload and download, must work well on a phone, since many students work from one. Heavy preview rendering should degrade gracefully on low-end devices.
- **Low-bandwidth friendly:** minimise page weight and allow resuming interrupted uploads where feasible.
- **Privacy:** documents are academic work and are treated as private. Files are not used for any other purpose, not shared, and are deleted on schedule.
- **Fidelity:** content is never altered. Only presentation changes.

## 9. Design Requirements

- Simple, calm, and professional interface; the primary journey is four steps (upload, template, review, download).
- App-style navigation rather than button-style navigation.
- A clear progress indicator through the steps.
- Template cards with real visual previews of the cover page and a sample body page.
- The design is created in Figma first, then handed over for implementation.

## 10. Success Metrics

| Metric | Target (first 3 months, to be confirmed) |
|---|---|
| Documents successfully formatted without manual fixes | 70% or higher |
| Median time from upload to download | Under 5 minutes |
| Users who download at least one output | 60% or higher of those who upload |
| Returning users (formatted more than one document) | 25% or higher |
| Satisfaction rating of the result | 4 out of 5 or higher |

## 11. Scope and Phasing

### MVP (v1)

- .docx upload
- One general academic template, accepted by most schools
- Automatic structure detection with a review report
- Front matter pages, table of contents, page numbering by section, APA reference formatting, and support for equations and code listings
- PDF and Word export, free to use at launch
- Phone-friendly web app (web only for now; no Android or iOS app yet)

### v2

- School and department specific templates
- Template customisation (font, spacing, margins)
- PDF and pasted-text input
- Other citation styles (Harvard, MLA, Chicago)
- Saved history and re-formatting after edits

### Later

- Paid plans (only after the free launch has been tested), print-shop mode for batches, and an Android app
- Supervisor sharing and comments
- Slide handout generation from the same document

## 12. Risks and Mitigations

| Risk | Impact | Mitigation |
|---|---|---|
| Messy uploads make heading detection unreliable | Wrong structure, broken table of contents | Confidence scoring, review step, and manual correction before export |
| Complex content (equations, text boxes, tracked changes) breaks | Corrupted output | Leave such elements untouched and flag them; test on a large set of real project files |
| Different schools require different formats | Users reject templates that do not match | Start with the most common standard and add school templates early in v2 |
| Word and PDF render differently | Mismatch between outputs | Generate the PDF from the same formatted source and test across Word versions |
| Trust and privacy concerns about uploading a project | Low adoption | Clear privacy statement, automatic deletion and no sharing |

## 13. Decisions and Open Questions

### Decided

1. **Template standard:** v1 launches with one general template built from requirements common to most schools. School-specific templates come later.
2. **Pricing:** free at launch, to test demand and usage. Paid plans are considered only after that.
3. **Platform:** web app only for now. No Android or iOS app.
4. **Editing:** strictly upload, format and download. No text editing inside the app.
5. **Citations:** APA first. Other styles come later.
6. **Equations and code listings:** supported in v1.

### Still open

1. **Product name:** choose from a shortlist (Formatly, Neatly, PrintReady, Finalist), then check that the domain and social handles are free.
2. **General template values:** which margins, font, spacing and page-numbering values to use. Compare the format guides of three to five schools and take the values they share.
3. **Free-tier limits:** how many documents per person per day and the maximum file size, so server costs stay under control.

## 14. Next Steps

1. Collect the format guides of three to five schools and use the values they share to define the general template.
2. Collect 10 to 20 real, messy project files as test material.
3. Design the four-step flow and template gallery in Figma.
4. Build a prototype that formats one template end to end and test it on the sample files.
