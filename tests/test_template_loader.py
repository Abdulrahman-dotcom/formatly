import json

import pytest

from app.template_loader import (
    PROJECT_ROOT,
    TemplateLoadError,
    Template,
    list_templates,
    load_template,
    main,
)


def _template_data():
    path = PROJECT_ROOT / "templates" / "general-academic.json"
    return json.loads(path.read_text(encoding="utf-8"))


def _write_template(tmp_path, data, filename="general-academic.json"):
    path = tmp_path / filename
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return path


def test_general_academic_template_loads_with_default_values():
    template = load_template("general-academic")

    assert template.id == "general-academic"
    assert template.page.size == "A4"
    assert template.page.orientation == "portrait"
    assert template.margins_cm.model_dump() == {
        "top": 2.54, "bottom": 2.54, "left": 3.81, "right": 2.54,
    }
    assert template.body.model_dump() == {
        "font_name": "Times New Roman", "font_size_pt": 12.0,
        "line_spacing": 1.5, "space_after_pt": 0.0,
        "empty_paragraph_line_spacing": 0.8,
        "empty_paragraph_space_before_pt": 0.0,
        "empty_paragraph_space_after_pt": 0.0,
        "alignment": "justify", "first_line_indent_cm": 0.0,
    }
    assert template.headings.level_1.font_size_pt == 14
    assert template.headings.level_1.bold is True
    assert template.headings.level_1.all_caps is True
    assert template.headings.level_1.alignment == "center"
    assert template.headings.level_1.page_break_before is True
    assert template.headings.level_1.line_spacing == 1.0
    assert template.headings.level_2.page_break_before is False
    assert template.headings.level_2.line_spacing == 1.0
    assert template.headings.level_3.italic is True
    assert template.headings.level_3.line_spacing == 1.0
    assert template.front_matter.page_number_format == "lower-roman"
    assert template.front_matter.show_number_on_cover is False
    assert template.main_body.page_number_format == "decimal"
    assert template.main_body.start_at == 1
    assert template.main_body.number_position == "bottom-center"
    assert template.tables.model_dump() == {
        "line_spacing": 1.0, "space_after_pt": 0.0, "first_line_indent_cm": 0.0,
    }
    assert template.captions.font_size_pt == 11
    assert template.captions.figure_caption_position == "below"
    assert template.captions.table_caption_position == "above"
    assert template.references.style == "apa7"
    assert template.references.hanging_indent_cm == 1.27
    assert template.table_of_contents.levels_included == 3
    assert template.table_of_contents.include_front_matter is False
    assert template.table_of_contents.indent_per_level_cm == 0.75
    assert template.table_of_contents.entry_font_size_pt == 12
    assert template.table_of_contents.entry_line_spacing == 1.0
    assert template.table_of_contents.space_after_pt == 6
    assert template.table_of_contents.bold_level_1 is False
    assert template.list_of_figures.title_text == "LIST OF FIGURES"
    assert template.list_of_tables.title_text == "LIST OF TABLES"
    assert template.code_listing.font_name == "Consolas"
    assert template.equations.alignment == "center"


def test_list_templates_returns_only_general_academic():
    templates = list_templates()
    assert len(templates) == 1
    assert (templates[0].id, templates[0].name) == ("general-academic", "General Academic")
    assert templates[0].description


def test_missing_template_has_friendly_error(tmp_path):
    with pytest.raises(TemplateLoadError, match=r"missing-template.*missing-template\.json.*not found"):
        load_template("missing-template", templates_dir=tmp_path)


def test_empty_template_has_friendly_error(tmp_path):
    (tmp_path / "general-academic.json").write_text("  ", encoding="utf-8")
    with pytest.raises(TemplateLoadError, match=r"general-academic\.json.*empty"):
        load_template("general-academic", templates_dir=tmp_path)


def test_invalid_json_has_friendly_error(tmp_path):
    (tmp_path / "general-academic.json").write_text("{bad json", encoding="utf-8")
    with pytest.raises(TemplateLoadError, match=r"general-academic\.json.*invalid JSON"):
        load_template("general-academic", templates_dir=tmp_path)


@pytest.mark.parametrize(("mutate", "field", "value"), [
    (lambda data: data["body"].update({"font_famly": "Times New Roman"}), "body.font_famly", "unknown field"),
    (lambda data: data["margins_cm"].update({"left": -1}), "margins_cm.left", "between 0 and 10"),
    (lambda data: data["body"].update({"font_size_pt": 200}), "body.font_size_pt", "between 6 and 72"),
    (lambda data: data["body"].update({"line_spacing": 10}), "body.line_spacing", "between 0.8 and 3.0"),
    (lambda data: data["body"].update({"alignment": "centre"}), "body.alignment", "unsupported value"),
    (lambda data: data["headings"]["level_2"].update({"line_spacing": 3.1}), "headings.level_2.line_spacing", "between 0.8 and 3.0"),
])
def test_invalid_fields_name_template_file_and_field(tmp_path, mutate, field, value):
    data = _template_data()
    mutate(data)
    _write_template(tmp_path, data)

    with pytest.raises(TemplateLoadError) as exc_info:
        load_template("general-academic", templates_dir=tmp_path)

    message = str(exc_info.value)
    assert "general-academic.json" in message
    assert field in message
    assert value in message


def test_model_dump_round_trips_without_changes():
    template = load_template("general-academic")
    restored = Template.model_validate(template.model_dump())
    assert restored == template
    assert restored.model_dump() == template.model_dump()


@pytest.mark.parametrize(("field", "value"), [
    ("front_matter", "lower-letter"),
    ("front_matter", "upper-letter"),
    ("main_body", "lower-letter"),
    ("main_body", "upper-letter"),
])
def test_template_accepts_letter_page_number_formats(tmp_path, field, value):
    data = _template_data()
    section = "front_matter" if field == "front_matter" else "main_body"
    data[section]["page_number_format"] = value
    _write_template(tmp_path, data)

    template = load_template("general-academic", templates_dir=tmp_path)

    assert getattr(template, section).page_number_format == value


def test_cli_lists_from_project_root_even_when_called_elsewhere(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    assert main([]) == 0
    output = capsys.readouterr().out
    assert "general-academic" in output
    assert "General Academic" in output


def test_cli_prints_readable_template_summary(capsys):
    assert main(["general-academic"]) == 0
    output = capsys.readouterr().out
    assert "Page: A4, portrait" in output
    assert "Margins (cm): top 2.54" in output
    assert "Body: Times New Roman 12 pt" in output
    assert "Level 1" in output
    assert "front matter lower-roman" in output
