# Formatly template specification

Templates are UTF-8 JSON data files in `templates/`. The loader validates each file against Pydantic v2 models. A template contains presentation values only; formatting code must read these values rather than hard-code margins, fonts, or spacing.

**The values in `templates/general-academic.json` are defaults to verify against school format guides.** They are a starting point for a general academic report and are not claims about every Nigerian university. Check the format guides of several schools before treating them as a standard.

## Fields

| JSON field | Meaning | Unit / allowed values | Current default |
|---|---|---|---|
| `id` | Stable template identifier and JSON filename stem | Lowercase letters, digits, and hyphens; must match the filename | `general-academic` |
| `name` | Display name | Non-empty text | `General Academic` |
| `description` | Short summary for template selection | Non-empty text | General-purpose academic project report; confirm with school |
| `version` | Template data version | Non-empty text | `1.0.0` |
| `page.size` | Paper size | `A4`, `A3`, `A5`, `Letter`, `Legal` | `A4` |
| `page.orientation` | Page orientation | `portrait`, `landscape` | `portrait` |
| `margins_cm.top` | Top page margin | Centimetres; 0–10 | 2.54 |
| `margins_cm.bottom` | Bottom page margin | Centimetres; 0–10 | 2.54 |
| `margins_cm.left` | Left and binding margin | Centimetres; 0–10 | 3.81 |
| `margins_cm.right` | Right page margin | Centimetres; 0–10 | 2.54 |
| `body.font_name` | Body typeface | Non-empty font name | `Times New Roman` |
| `body.font_size_pt` | Body type size | Points; 6–72 | 12 |
| `body.line_spacing` | Body line-height multiplier | Multiplier; 0.8–3.0 | 1.5 |
| `body.space_after_pt` | Space after body paragraphs | Points; zero or greater | 0 |
| `body.empty_paragraph_line_spacing` | Line-height multiplier for content-free blank paragraphs; paragraphs are kept but compacted to avoid blank pages | Multiplier; 0.8–3.0 | 0.8 |
| `body.empty_paragraph_space_before_pt` / `body.empty_paragraph_space_after_pt` | Spacing around content-free blank paragraphs | Points; zero or greater | 0 |
| `body.alignment` | Body paragraph alignment | `justify`, `left` | `justify` |
| `body.first_line_indent_cm` | First-line paragraph indent | Centimetres; zero or greater | 0 |
| `headings.level_1` | Chapter heading style | See [heading style fields](#heading-style-fields) | 14 pt Times New Roman, bold, all caps, centered, page break before, 0 pt before / 12 pt after, 1.0 line spacing |
| `headings.level_2` | Section heading style | See [heading style fields](#heading-style-fields) | 12 pt Times New Roman, bold, left, 12 pt before / 6 pt after, no page break, 1.0 line spacing |
| `headings.level_3` | Subsection heading style | See [heading style fields](#heading-style-fields) | 12 pt Times New Roman, bold italic, left, 6 pt before / 6 pt after, no page break, 1.0 line spacing |
| `front_matter.page_number_format` | Front matter and optional cover numbering format | `lower-roman`, `upper-roman`, `decimal`, `lower-letter`, `upper-letter` | `lower-roman` |
| `front_matter.show_number_on_cover` | Whether the cover shows a page number | Boolean | `false` |
| `front_matter.cover_title_font_size_pt` | Cover title size | Points; 6–72 | 16 |
| `front_matter.cover_alignment` | Cover title alignment | `left`, `center`, `right`, `justify` | `center` |
| `front_matter.section_order` | Sequence of front matter sections | Items: `cover`, `title_page`, `certification`, `dedication`, `acknowledgements`, `abstract`, `table_of_contents`, `list_of_figures`, `list_of_tables` | Cover, title page, certification, dedication, acknowledgements, abstract, table of contents, list of figures, list of tables |
| `front_matter.cover` / `front_matter.title_page` | Opt-in generated cover and title page layout | Page settings with ordered `lines`; each line has an id, placeholder text, font size, emphasis, alignment and spacing; optional `requires` placeholder names control omission. Page breaks are booleans; optional border has `enabled` and `width_pt` (0.25–12). | See the JSON for `general-academic`; border is off unless enabled |
| `main_body.page_number_format` | Main body numbering format | `lower-roman`, `upper-roman`, `decimal`, `lower-letter`, `upper-letter` | `decimal` |
| `main_body.start_at` | First main-body page number | Integer; at least 1 | 1 |
| `main_body.number_position` | Main-body page number placement | `top-left`, `top-center`, `top-right`, `bottom-left`, `bottom-center`, `bottom-right` | `bottom-center` |

| `tables.line_spacing` | Line-height multiplier for paragraphs in existing table cells | Multiplier; 0.8–3.0 | 1.0 |
| `tables.space_after_pt` | Space after paragraphs in table cells | Points; zero or greater | 0 |
| `tables.first_line_indent_cm` | First-line indent for table-cell paragraphs | Centimetres; zero or greater | 0 |
| `captions.font_size_pt` | Figure and table caption size | Points; 6–72 | 11 |
| `captions.bold` | Bold captions | Boolean | `false` |
| `captions.italic` | Italic captions | Boolean | `false` |
| `captions.alignment` | Caption alignment | `left`, `center`, `right`, `justify` | `center` |
| `captions.figure_caption_position` | Figure caption location | `above`, `below` | `below` |
| `captions.table_caption_position` | Table caption location | `above`, `below` | `above` |
| `references.style` | Reference style identifier | `apa7` | `apa7` |
| `references.hanging_indent_cm` | Hanging indent for reference entries | Centimetres; zero or greater | 1.27 |
| `references.line_spacing` | Reference-list line-height multiplier | Multiplier; 0.8–3.0 | 1.0 |
| `references.space_after_pt` | Space after each reference entry | Points; zero or greater | 6 |
| `references.heading_text` | Reference section heading | Non-empty text | `REFERENCES` |
| `table_of_contents.levels_included` | Maximum heading depth in the contents | Integer; 1–3 | 3 |
| `table_of_contents.dot_leader` | Use dotted leaders between titles and page numbers | Boolean | `true` |
| `table_of_contents.title_text` | Contents page title | Non-empty text | `TABLE OF CONTENTS` |
| `table_of_contents.include_front_matter` | Include detected front matter headings in the Word heading styles and contents | Boolean | `false` |
| `table_of_contents.indent_per_level_cm` | Left indent added at each contents level | Centimetres; zero or greater | `0.75` |
| `table_of_contents.entry_font_size_pt` | Contents entry type size | Points; 6–72 | `12` |
| `table_of_contents.entry_line_spacing` | Contents entry line-height multiplier | 0.8–3.0 | `1.0` |
| `table_of_contents.space_after_pt` | Space after contents entries | Points; zero or greater | `6` |
| `table_of_contents.bold_level_1` | Bold level-1 contents entries | Boolean | `false` |
| `list_of_figures.title_text` | List of Figures page title | Non-empty text | `LIST OF FIGURES` |
| `list_of_figures.entry_font_size_pt` | Figure-list entry type size | Points; 6–72 | `12` |
| `list_of_tables.title_text` | List of Tables page title | Non-empty text | `LIST OF TABLES` |
| `list_of_tables.entry_font_size_pt` | Table-list entry type size | Points; 6–72 | `12` |
| `code_listing.font_name` | Code listing typeface | Non-empty font name | `Consolas` |
| `code_listing.font_size_pt` | Code listing size | Points; 6–72 | 10 |
| `code_listing.line_spacing` | Code listing line-height multiplier | Multiplier; 0.8–3.0 | 1.0 |
| `equations.alignment` | Equation alignment | `left`, `center`, `right` | `center` |

Phase 4 creates Word sections at detected front matter and main body boundaries. It restarts front matter numbering at 1 and main body numbering at `main_body.start_at`. The `main_body.number_position` setting controls page number placement for both numbered sections; top positions use the header, bottom positions use the footer. Each section gets its own unlinked footer, and the cover footer is empty unless `front_matter.show_number_on_cover` is true.

### Heading style fields

Each of `headings.level_1`, `headings.level_2`, and `headings.level_3` contains:

| Field | Meaning | Unit / allowed values |
|---|---|---|
| `font_name` | Heading typeface | Non-empty font name |
| `font_size_pt` | Heading type size | Points; 6–72 |
| `bold` | Use bold text | Boolean |
| `italic` | Use italic text | Boolean |
| `all_caps` | Display heading text in capitals | Boolean |
| `alignment` | Heading alignment | `left`, `center`, `right`, `justify` |
| `space_before_pt` | Space before the heading | Points; zero or greater |
| `space_after_pt` | Space after the heading | Points; zero or greater |
| `page_break_before` | Start the heading on a new page | Boolean |
| `line_spacing` | Heading line-height multiplier | Multiplier; 0.8–3.0 | 1.0 |

## Validation and loading

- Unknown fields and unsupported enum values are rejected.
- Font sizes must be between 6 and 72 pt; line spacing must be between 0.8 and 3.0.
- Margins must be between 0 and 10 cm. Other indent lengths and paragraph spacing values cannot be negative.
- Empty files, malformed JSON, missing templates, and invalid fields produce a friendly error naming the template file and field where applicable.
- Template files are read as UTF-8 and are never modified by the loader.
- The default template directory is resolved from the project location, not the current working directory.

Use `python -m app.template_loader` to list templates or `python -m app.template_loader general-academic` to view a readable summary.

### Front matter generation

The general academic cover and title page layouts are **defaults to verify against school guides**, not universal Nigerian university rules. Generation is opt-in through `cover_mode="generate"`; the default `keep` mode preserves the original cover content. Lines use plain placeholders: `{title}`, `{author}`, `{matric_number}`, `{department}`, `{faculty}`, `{institution}`, `{degree}`, `{supervisor}`, and `{month_year}`. Missing values omit the affected line and are reported. No date, institution, degree, or personal detail is guessed. Supplied details are trimmed, whitespace-collapsed, and limited to 200 characters each (300 for title). Generated paragraphs use `Formatly Cover` and `Formatly Title Page` styles for safe repeat runs.

Phase 6 uses real Word `TOC` fields for the contents and caption lists. The fields include cached entries and page references for viewers that do not update fields. `table_of_contents.include_front_matter` defaults to false, so detected front matter uses the separate `Formatly Front Heading` style and stays out of Word's built-in heading collection. Figure and table captions receive `Formatly Figure Caption` and `Formatly Table Caption` styles. These settings and titles are template data; no page layout values are embedded in the formatter.
