"""Load and validate data-driven Formatly templates."""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Literal

from pydantic import BaseModel, ConfigDict, Field, ValidationError, field_validator


PROJECT_ROOT = Path(__file__).resolve().parents[1]
TEMPLATES_DIR = PROJECT_ROOT / "templates"

PageSize = Literal["A4", "A3", "A5", "Letter", "Legal"]
Orientation = Literal["portrait", "landscape"]
BodyAlignment = Literal["justify", "left"]
Alignment = Literal["left", "center", "right", "justify"]
PageNumberFormat = Literal[
    "lower-roman", "upper-roman", "decimal", "lower-letter", "upper-letter",
]
PageNumberPosition = Literal[
    "top-left", "top-center", "top-right",
    "bottom-left", "bottom-center", "bottom-right",
]
CaptionPosition = Literal["above", "below"]
ReferenceStyle = Literal["apa7"]


class TemplateModel(BaseModel):
    """Base model that rejects misspelled or unsupported template fields."""

    model_config = ConfigDict(extra="forbid")


class PageSettings(TemplateModel):
    size: PageSize
    orientation: Orientation


class Margins(TemplateModel):
    top: float = Field(ge=0, le=10)
    bottom: float = Field(ge=0, le=10)
    left: float = Field(ge=0, le=10)
    right: float = Field(ge=0, le=10)


class BodySettings(TemplateModel):
    font_name: str = Field(min_length=1)
    font_size_pt: float = Field(ge=6, le=72)
    line_spacing: float = Field(ge=0.8, le=3.0)
    space_after_pt: float = Field(ge=0)
    empty_paragraph_line_spacing: float = Field(ge=0.8, le=3.0)
    empty_paragraph_space_before_pt: float = Field(ge=0)
    empty_paragraph_space_after_pt: float = Field(ge=0)
    alignment: BodyAlignment
    first_line_indent_cm: float = Field(ge=0)


class HeadingLevelSettings(TemplateModel):
    font_name: str = Field(min_length=1)
    font_size_pt: float = Field(ge=6, le=72)
    bold: bool
    italic: bool
    all_caps: bool
    alignment: Alignment
    space_before_pt: float = Field(ge=0)
    space_after_pt: float = Field(ge=0)
    page_break_before: bool
    line_spacing: float = Field(ge=0.8, le=3.0)


class HeadingSettings(TemplateModel):
    level_1: HeadingLevelSettings
    level_2: HeadingLevelSettings
    level_3: HeadingLevelSettings


class FrontMatterSettings(TemplateModel):
    page_number_format: PageNumberFormat
    show_number_on_cover: bool
    cover_title_font_size_pt: float = Field(ge=6, le=72)
    cover_alignment: Alignment
    section_order: list[Literal[
        "cover", "title_page", "certification", "dedication", "acknowledgements",
        "abstract", "table_of_contents", "list_of_figures", "list_of_tables",
    ]]
    cover: "FrontPageSettings"
    title_page: "FrontPageSettings"


class FrontPageLine(TemplateModel):
    id: str = Field(min_length=1)
    text: str
    font_size_pt: float = Field(ge=1, le=72)
    bold: bool
    italic: bool
    all_caps: bool
    alignment: Alignment
    space_before_pt: float = Field(ge=0)
    space_after_pt: float = Field(ge=0)
    requires: list[str] | None = None

    @field_validator("requires")
    @classmethod
    def validate_requires(cls, value):
        allowed = {"title", "author", "matric_number", "department", "faculty",
                   "institution", "degree", "supervisor", "month_year"}
        unknown = set(value or []) - allowed
        if unknown:
            raise ValueError(f"requires contains unknown placeholder(s): {', '.join(sorted(unknown))}")
        return value

    @field_validator("text")
    @classmethod
    def validate_text_placeholders(cls, value):
        allowed = {"title", "author", "matric_number", "department", "faculty",
                   "institution", "degree", "supervisor", "month_year"}
        for name in re.findall(r"\{([^{}]+)\}", value):
            if name not in allowed:
                raise ValueError(f"text contains unknown placeholder {{{name}}}")
        return value


class FrontPageSettings(TemplateModel):
    lines: list[FrontPageLine]
    page_break_before: bool = False
    page_break_after: bool = False
    border: "PageBorderSettings | None" = None


class PageBorderSettings(TemplateModel):
    enabled: bool = False
    width_pt: float = Field(default=1, ge=0.25, le=12)


FrontMatterSettings.model_rebuild()
FrontPageSettings.model_rebuild()


class MainBodySettings(TemplateModel):
    page_number_format: PageNumberFormat
    start_at: int = Field(ge=1)
    number_position: PageNumberPosition


class TableTextSettings(TemplateModel):
    """Paragraph spacing for text inside existing table cells."""

    line_spacing: float = Field(ge=0.8, le=3.0)
    space_after_pt: float = Field(ge=0)
    first_line_indent_cm: float = Field(ge=0)


class CaptionSettings(TemplateModel):
    font_size_pt: float = Field(ge=6, le=72)
    bold: bool
    italic: bool
    alignment: Alignment
    figure_caption_position: CaptionPosition
    table_caption_position: CaptionPosition


class ReferenceSettings(TemplateModel):
    style: ReferenceStyle
    hanging_indent_cm: float = Field(ge=0)
    line_spacing: float = Field(ge=0.8, le=3.0)
    space_after_pt: float = Field(ge=0)
    heading_text: str = Field(min_length=1)


class TableOfContentsSettings(TemplateModel):
    levels_included: int = Field(default=3, ge=1, le=3)
    dot_leader: bool = True
    title_text: str = Field(default="TABLE OF CONTENTS", min_length=1)
    include_front_matter: bool = False
    indent_per_level_cm: float = Field(default=0.75, ge=0, le=10)
    entry_font_size_pt: float = Field(default=12, ge=6, le=72)
    entry_line_spacing: float = Field(default=1.0, ge=0.8, le=3.0)
    space_after_pt: float = Field(default=6, ge=0)
    bold_level_1: bool = False


class ListPageSettings(TemplateModel):
    title_text: str = Field(min_length=1)
    entry_font_size_pt: float = Field(default=12, ge=6, le=72)


class CodeListingSettings(TemplateModel):
    font_name: str = Field(min_length=1)
    font_size_pt: float = Field(ge=6, le=72)
    line_spacing: float = Field(ge=0.8, le=3.0)


class EquationSettings(TemplateModel):
    alignment: Literal["left", "center", "right"]


class Template(TemplateModel):
    id: str = Field(pattern=r"^[a-z0-9]+(?:-[a-z0-9]+)*$")
    name: str = Field(min_length=1)
    description: str = Field(min_length=1)
    version: str = Field(min_length=1)
    page: PageSettings
    margins_cm: Margins
    body: BodySettings
    headings: HeadingSettings
    front_matter: FrontMatterSettings
    main_body: MainBodySettings
    tables: TableTextSettings
    captions: CaptionSettings
    references: ReferenceSettings
    table_of_contents: TableOfContentsSettings
    list_of_figures: ListPageSettings
    list_of_tables: ListPageSettings
    code_listing: CodeListingSettings
    equations: EquationSettings


class TemplateSummary(TemplateModel):
    id: str
    name: str
    description: str


class TemplateLoadError(ValueError):
    """A user-facing error while locating, reading, or validating a template."""


def _validation_message(
    error: dict, *, template_id: str, filename: str,
) -> str:
    location = ".".join(str(part) for part in error.get("loc", ())) or "document"
    error_type = error.get("type", "")
    value = error.get("input")
    if error_type == "extra_forbidden":
        message = "is an unknown field"
    elif location.startswith("margins_cm."):
        message = "must be between 0 and 10 cm"
    elif location.endswith("font_size_pt") or location == "front_matter.cover_title_font_size_pt":
        message = "must be between 6 and 72 pt"
    elif location.endswith("line_spacing"):
        message = "must be between 0.8 and 3.0"
    elif error_type == "literal_error":
        message = "has an unsupported value"
    elif error_type in {"greater_than_equal", "greater_than"}:
        message = f"must be at least {error.get('ctx', {}).get('ge', error.get('ctx', {}).get('gt'))}"
    elif error_type in {"less_than_equal", "less_than"}:
        message = f"must be at most {error.get('ctx', {}).get('le', error.get('ctx', {}).get('lt'))}"
    else:
        message = f"is invalid ({error.get('msg', 'check this value')})"
    return f"Template {template_id} ({filename}): {location} {message}, got {value!r}."


def _template_directory(templates_dir: str | Path | None) -> Path:
    return Path(templates_dir) if templates_dir is not None else TEMPLATES_DIR


def load_template(template_id: str, *, templates_dir: str | Path | None = None) -> Template:
    """Load one named JSON template and return its validated Pydantic model."""
    if not re.fullmatch(r"[a-z0-9]+(?:-[a-z0-9]+)*", template_id):
        raise TemplateLoadError(f"Invalid template id {template_id!r}; use lowercase letters, numbers, and hyphens.")
    directory = _template_directory(templates_dir)
    path = directory / f"{template_id}.json"
    if not path.is_file():
        raise TemplateLoadError(
            f"Template {template_id} ({path.name}): file was not found in {directory}."
        )
    try:
        contents = path.read_text(encoding="utf-8")
    except (OSError, UnicodeError) as exc:
        raise TemplateLoadError(f"Template {template_id} ({path.name}): could not be read as UTF-8 JSON.") from exc
    if not contents.strip():
        raise TemplateLoadError(f"Template {template_id} ({path.name}): file is empty.")
    try:
        data = json.loads(contents)
    except json.JSONDecodeError as exc:
        raise TemplateLoadError(
            f"Template {template_id} ({path.name}): invalid JSON at line {exc.lineno}, column {exc.colno}."
        ) from exc
    try:
        template = Template.model_validate(data)
    except ValidationError as exc:
        details = " ".join(
            _validation_message(error, template_id=template_id, filename=path.name)
            for error in exc.errors(include_url=False)
        )
        raise TemplateLoadError(details) from exc
    if template.id != template_id:
        raise TemplateLoadError(
            f"Template {template_id} ({path.name}): id must match the filename, got {template.id!r}."
        )
    return template


def list_templates(*, templates_dir: str | Path | None = None) -> list[TemplateSummary]:
    """List validated template metadata in the project templates directory."""
    directory = _template_directory(templates_dir)
    if not directory.is_dir():
        return []
    return [
        TemplateSummary(id=(template := load_template(path.stem, templates_dir=directory)).id,
                       name=template.name, description=template.description)
        for path in sorted(directory.glob("*.json"), key=lambda item: item.name.casefold())
    ]


def _summary(template: Template) -> str:
    lines = [
        f"{template.name} ({template.id}, version {template.version})",
        f"Page: {template.page.size}, {template.page.orientation}",
        ("Margins (cm): "
         f"top {template.margins_cm.top:g}, bottom {template.margins_cm.bottom:g}, "
         f"left/binding {template.margins_cm.left:g}, right {template.margins_cm.right:g}"),
        ("Body: "
         f"{template.body.font_name} {template.body.font_size_pt:g} pt, "
         f"{template.body.line_spacing:g} line spacing, {template.body.alignment}"),
    ]
    for level in ("level_1", "level_2", "level_3"):
        heading = getattr(template.headings, level)
        lines.append(
            f"{level.replace('_', ' ').title()}: {heading.font_name} {heading.font_size_pt:g} pt, "
            f"alignment {heading.alignment}, page break before {heading.page_break_before}"
        )
    lines.extend([
        ("Page numbering: "
         f"front matter {template.front_matter.page_number_format}, "
         f"cover number {template.front_matter.show_number_on_cover}; "
         f"main body {template.main_body.page_number_format} from {template.main_body.start_at}, "
         f"{template.main_body.number_position}"),
        f"References: {template.references.style}, heading {template.references.heading_text}",
    ])
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="List or inspect Formatly JSON templates")
    parser.add_argument("template_id", nargs="?", help="template id to inspect")
    args = parser.parse_args(argv)
    try:
        if args.template_id:
            print(_summary(load_template(args.template_id)))
        else:
            templates = list_templates()
            if not templates:
                print("No templates found.")
            for template in templates:
                print(f"{template.id} — {template.name}: {template.description}")
    except TemplateLoadError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
