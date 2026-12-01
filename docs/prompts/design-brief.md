# Formatly: front-end design brief

For Figma. Design mobile first (390 px wide), then a desktop layout (1280 px). Many users will be students on a phone, often on a slow connection, so keep it light and clear.

## What Formatly does

A student uploads a Word document (a project write-up). Formatly formats it so it is neat and ready to print: margins, spacing, headings, page numbers. The student downloads the result as PDF, Word, or both. It is free. It never edits the student's wording, and it says so.

## Feel

Calm, clear, trustworthy, a little academic. Not a tech dashboard. It should feel like a tool a student can trust with their final-year project the night before submission.

- One accent colour, plenty of white space, one readable typeface.
- Large tap targets (at least 48 px). Short sentences. No jargon.
- Light mode first. Dark mode later.

## Navigation (important)

Use app-style navigation, not a row of plain buttons.

- A top app bar with a back arrow, the step title, and "Step 2 of 4".
- A progress indicator under the bar (a segmented line or dots).
- One main action per screen, in a sticky bar at the bottom of the screen on mobile (for example "Continue").
- On desktop, show the same four steps as a vertical stepper on the left and the content on the right.
- Later versions may add a bottom tab bar (Format, My files, Help). Leave room for it, but do not design it now.

## The four steps

### 1. Upload
- A large drop zone (tap to choose a file on a phone). Text: "Upload your project (.docx)".
- Small note: "Your words are never changed. Files are deleted after 24 hours."
- Limits shown quietly: .docx only, up to 25 MB.
- After choosing: file name, size, a remove button.
- Link: "Have a PDF? Convert it to Word first" (help text, not a feature).

### 2. Choose layout and output
- Template card (one for now: "General Academic", with a small preview of the cover page and a body page, and a line about "Margins, fonts and numbering used by most schools"). Design the card so a second and third template could sit beside it.
- Output choice: PDF, Word, or Both (segmented control, default Both).
- Helper text: "Check your school's guide. You can adjust the template later."
- Sticky button: "Format my document".

### 3. Review (the most important screen)
Shown after processing (a short loading state first: "Reading your document...", "Applying the layout...", "Adding page numbers...").
- Success summary: "Your document is ready". Under it, what Formatly found: title, chapters, headings by level, front matter pages, references, figures and tables.
- "Needs a look" section: items Formatly was unsure about (a heading it could not classify, a figure caption with no image), each with a short plain-language reason. Collapsed by default when empty: "Nothing to check".
- Warnings in plain language (for example "A PDF could not be made. Your Word file is ready.").
- Page preview: a scrollable strip of the first pages (placeholder images for now; the real preview comes later).
- Reassurance line: "Wording unchanged. Only layout was changed."
- Sticky button: "Continue to download".

### 4. Download
- Two clear file cards: the PDF and the Word file, each with a name, size, page count, and a Download button.
- Secondary actions: "Format another document", "Delete my files now".
- Short note: "Files are removed automatically after 24 hours."
- Small feedback prompt: "How did it look?" with a thumbs up and thumbs down (for v1 it only records the choice).

## States to design for every screen
- Empty, loading, success
- Error: wrong file type, file too large, damaged or password-protected file, server busy, PDF could not be made (with the Word file still offered)
- Offline or slow connection (a retry banner)
- Keep every message short, kind, and specific, never "Something went wrong".

## Components to define
App bar, step indicator, upload drop zone, file chip, template card, segmented control, primary and secondary buttons, status banner (info, warning, error, success), result summary card, "needs a look" list item, page thumbnail strip, download file card, toast, empty state.

## Content to use
- Product name: Formatly. Tagline: "Print-ready in minutes."
- Tone: friendly, direct, like a helpful senior student.

## What to hand to Codex
When the screens are ready, export frames as PNG (mobile and desktop) and share: colour values, the typeface, spacing scale, corner radius, and the component list. Codex builds the front end from those images, using plain HTML, CSS and JavaScript, calling the API described in docs/API.md.
