from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

from app.layout_quality import verify_layout


def test_layout_quality_reports_stranded_heading_and_unsplit_table(tmp_path):
    path = tmp_path / "layout.docx"
    document = Document()
    document.add_paragraph("CHAPTER ONE", style="Heading 1")
    table = document.add_table(rows=1, cols=1)
    table.cell(0, 0).text = "Table content"
    document.save(path)

    result = verify_layout(path)

    assert result.passed
    assert result.heading_count == 1
    assert result.orphan_heading_count == 1
    assert result.table_row_count == 1
    assert result.unsplittable_row_count == 1
