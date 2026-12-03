"""Read-only structural inventory for a source DOCX package."""
from __future__ import annotations

from dataclasses import asdict, dataclass, replace
from hashlib import sha256
from pathlib import Path
import posixpath
import re
from typing import Literal
from zipfile import BadZipFile, ZipFile
import xml.etree.ElementTree as ET

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.opc.exceptions import PackageNotFoundError
from docx.oxml.ns import qn
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph


_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
ObjectStatus = Literal["supported", "partially_understood", "unsupported"]
_REL_ATTRS = {
    "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id",
    "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed",
    "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}link",
}
_CAPTION = re.compile(
    r"^\s*(figure|fig\.|table|plate)\s+([A-Z]?\d+(?:[.-]\d+)*)\s*[:.\-]?",
    re.IGNORECASE,
)
_LEADING_NUMBER = re.compile(
    r"^\s*((?:chapter\s+(?:\d+|[ivxlcdm]+|one|two|three|four|five|six|seven|eight|nine|ten)"
    r"|\d+(?:\.\d+){0,3}|appendix\s+[A-Z]))\b",
    re.IGNORECASE,
)
_OBJECT_TAGS: dict[str, tuple[str, ObjectStatus]] = {
    "hyperlink": ("hyperlink", "supported"),
    "footnote": ("footnote", "partially_understood"),
    "endnote": ("endnote", "partially_understood"),
    "footnoteReference": ("footnote_reference", "partially_understood"),
    "endnoteReference": ("endnote_reference", "partially_understood"),
    "oMath": ("equation", "unsupported"),
    "oMathPara": ("equation", "unsupported"),
    "txbxContent": ("text_box", "unsupported"),
    "object": ("embedded_object", "unsupported"),
    "altChunk": ("alt_chunk", "unsupported"),
    "sdt": ("content_control", "partially_understood"),
    "ins": ("tracked_change", "partially_understood"),
    "del": ("tracked_change", "partially_understood"),
    "moveTo": ("tracked_change", "partially_understood"),
    "moveFrom": ("tracked_change", "partially_understood"),
    "drawing": ("drawing", "partially_understood"),
}
_HEADING_STYLE = re.compile(r"^heading\s*([1-9])$", re.IGNORECASE)


@dataclass(frozen=True)
class Classification:
    kind: str
    source: Literal["explicit", "inferred"]
    confidence: float
    signals: tuple[str, ...] = ()
    ambiguous: bool = False
    warnings: tuple[str, ...] = ()


@dataclass(frozen=True)
class NumberingInfo:
    kind: Literal["numbered", "bulleted", "unknown"]
    num_id: int | None = None
    level: int | None = None
    number_format: str | None = None
    level_text: str | None = None
    source: Literal["paragraph", "style"] = "paragraph"


@dataclass(frozen=True)
class HyperlinkInfo:
    element_id: str
    relationship_id: str | None
    target: str | None
    text: str
    is_external: bool | None


@dataclass(frozen=True)
class ParagraphModel:
    element_id: str
    order: int
    source_position: int | None
    source_part: str
    xml_path: str
    text: str
    style_name: str
    classification: Classification | None = None
    heading_level: int | None = None
    numbering: NumberingInfo | None = None
    alignment: str | None = None
    left_indent_emu: int | None = None
    right_indent_emu: int | None = None
    first_line_indent_emu: int | None = None
    space_before_emu: int | None = None
    space_after_emu: int | None = None
    line_spacing_value: float | None = None
    line_spacing_rule: str | None = None
    page_break_before: bool | None = None
    explicit_breaks: tuple[str, ...] = ()
    section_break_id: str | None = None
    parent_table_id: str | None = None
    parent_cell_id: str | None = None
    image_ids: tuple[str, ...] = ()
    hyperlinks: tuple[HyperlinkInfo, ...] = ()


@dataclass(frozen=True)
class TableCellModel:
    element_id: str
    row_index: int
    column_index: int
    grid_span: int
    horizontal_merge: str | None
    vertical_merge: str | None
    width_twips: int | None
    text: str
    elements: tuple[ParagraphModel | TableModel, ...]


@dataclass(frozen=True)
class TableModel:
    element_id: str
    order: int
    source_position: int | None
    source_part: str
    xml_path: str
    row_count: int
    column_count: int
    cells: tuple[TableCellModel, ...]
    style_name: str | None
    layout: str | None
    width_twips: int | None
    alignment: str | None
    header_rows: tuple[int, ...] = ()
    parent_table_id: str | None = None
    parent_cell_id: str | None = None
    caption_ids: tuple[str, ...] = ()


@dataclass(frozen=True)
class ImageModel:
    element_id: str
    order: int | None
    source_position: int | None
    source_part: str
    xml_path: str
    relationship_id: str | None
    target_part: str | None
    content_type: str | None
    image_type: str | None
    pixel_width: int | None
    pixel_height: int | None
    drawing_width_emu: int | None
    drawing_height_emu: int | None
    placement: str
    drawing_properties: tuple[tuple[str, str], ...]
    paragraph_id: str | None
    table_cell_id: str | None
    caption_ids: tuple[str, ...] = ()
    preservation_status: Literal["inventoried", "partially_understood", "unsupported"] = (
        "partially_understood"
    )


@dataclass(frozen=True)
class HeadingModel:
    element_id: str
    paragraph_id: str
    text: str
    level: int
    parent_heading_id: str | None
    child_heading_ids: tuple[str, ...]
    original_numbering: str | None
    order: int
    source: Literal["explicit", "inferred"]
    confidence: float
    ambiguous: bool
    signals: tuple[str, ...]
    warnings: tuple[str, ...] = ()


@dataclass(frozen=True)
class CaptionModel:
    element_id: str
    paragraph_id: str
    text: str
    category: Literal["figure", "table", "plate", "other"]
    original_numbering: str | None
    order: int
    source: Literal["explicit", "inferred"]
    confidence: float
    associated_object_id: str | None
    relationship_confidence: float
    warnings: tuple[str, ...] = ()


@dataclass(frozen=True)
class HeaderFooterReference:
    story_type: Literal["header", "footer"]
    variant: str
    relationship_id: str
    target_part: str | None
    linked_to_previous: bool


@dataclass(frozen=True)
class SectionModel:
    element_id: str
    section_index: int
    start_element_id: str | None
    end_element_id: str | None
    start_position: int
    end_position: int | None
    boundary_paragraph_id: str | None
    start_type: str | None
    page_width_emu: int | None
    page_height_emu: int | None
    orientation: str | None
    margin_top_emu: int | None
    margin_bottom_emu: int | None
    margin_left_emu: int | None
    margin_right_emu: int | None
    page_number_format: str | None
    page_number_start: int | None
    different_first_page: bool
    header_footer_references: tuple[HeaderFooterReference, ...]


@dataclass(frozen=True)
class RelationshipModel:
    source_part: str
    relationship_id: str
    relationship_type: str
    target: str
    target_part: str | None
    is_external: bool


@dataclass(frozen=True)
class PackagePartModel:
    part_name: str
    content_type: str | None
    size_bytes: int
    category: str


@dataclass(frozen=True)
class OtherObjectModel:
    element_id: str
    kind: str
    status: Literal["supported", "partially_understood", "unsupported"]
    source_part: str
    xml_path: str
    order: int
    relationship_ids: tuple[str, ...] = ()
    text: str = ""
    warnings: tuple[str, ...] = ()


@dataclass(frozen=True)
class StoryPartModel:
    part_name: str
    story_type: str
    relationship_ids: tuple[str, ...]
    paragraph_ids: tuple[str, ...]
    paragraph_texts: tuple[str, ...]
    table_count: int
    image_ids: tuple[str, ...]


@dataclass(frozen=True)
class DocumentMetadata:
    title: str | None = None
    subject: str | None = None
    author: str | None = None
    keywords: str | None = None
    comments: str | None = None
    category: str | None = None
    identifier: str | None = None
    language: str | None = None
    revision: str | None = None
    created: str | None = None
    modified: str | None = None


@dataclass(frozen=True)
class DocumentInformation:
    document_id: str
    original_filename: str
    page_width_emu: int | None
    page_height_emu: int | None
    orientation: str | None
    margin_top_emu: int | None
    margin_bottom_emu: int | None
    margin_left_emu: int | None
    margin_right_emu: int | None
    section_count: int
    paragraph_count: int
    table_count: int
    image_count: int
    metadata: DocumentMetadata


@dataclass(frozen=True)
class DocumentModel:
    info: DocumentInformation
    elements: tuple[ParagraphModel | TableModel, ...]
    headings: tuple[HeadingModel, ...]
    captions: tuple[CaptionModel, ...]
    sections: tuple[SectionModel, ...]
    images: tuple[ImageModel, ...]
    stories: tuple[StoryPartModel, ...]
    relationships: tuple[RelationshipModel, ...]
    package_parts: tuple[PackagePartModel, ...]
    other_objects: tuple[OtherObjectModel, ...]
    warnings: tuple[str, ...] = ()

    @property
    def document_id(self) -> str:
        return self.info.document_id

    @property
    def original_filename(self) -> str:
        return self.info.original_filename

    def to_dict(self) -> dict:
        """Return a JSON-serializable snapshot of the complete model."""
        return asdict(self)


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _part_name(value) -> str:
    return str(value).lstrip("/")


def _parent_of(element, parents: dict | None = None):
    if hasattr(element, "getparent"):
        return element.getparent()
    return parents.get(element) if parents is not None else None


def _element_path(element, parents: dict | None = None) -> str:
    parts = []
    current = element
    while current is not None:
        parent = _parent_of(current, parents)
        if parent is None:
            parts.append(f"{_local_name(current.tag)}[1]")
            break
        siblings = [child for child in parent if child.tag == current.tag]
        parts.append(f"{_local_name(current.tag)}[{siblings.index(current) + 1}]")
        current = parent
    return "/" + "/".join(reversed(parts))


def _stable_id(document_id: str, part_name: str, xml_path: str, kind: str) -> str:
    source = f"{document_id}\0{part_name}\0{xml_path}\0{kind}".encode("utf-8")
    return f"{kind}-{sha256(source).hexdigest()[:24]}"


def _as_emu(value) -> int | None:
    return int(value) if value is not None else None


def _xml_value(element, tag: str) -> str | None:
    if element is None:
        return None
    if tag == "w:val":
        return element.get(qn(tag))
    child = element.find(qn(tag))
    return child.get(qn("w:val")) if child is not None else None


def _relationship_owner(name: str) -> str:
    if name == "_rels/.rels":
        return ""
    folder, rels_name = posixpath.split(name)
    if not folder.endswith("/_rels") or not rels_name.endswith(".rels"):
        return ""
    owner_folder = folder[: -len("/_rels")]
    owner_name = rels_name[:-len(".rels")]
    return posixpath.join(owner_folder, owner_name)


def _resolve_target(source_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(source_part), target))


def _inventory_package(path: Path) -> tuple[
    tuple[PackagePartModel, ...],
    tuple[RelationshipModel, ...],
    list[tuple[str, ET.Element]],
    list[str],
]:
    warnings: list[str] = []
    package_parts = []
    relationships = []
    xml_roots: list[tuple[str, ET.Element]] = []

    with ZipFile(path) as archive:
        names = set(archive.namelist())
        defaults: dict[str, str] = {}
        overrides: dict[str, str] = {}
        try:
            content_root = ET.fromstring(archive.read("[Content_Types].xml"))
            for entry in content_root.findall(f"{{{_CT_NS}}}Default"):
                defaults[entry.get("Extension", "").casefold()] = entry.get("ContentType", "")
            for entry in content_root.findall(f"{{{_CT_NS}}}Override"):
                overrides[entry.get("PartName", "").lstrip("/")] = entry.get("ContentType", "")
        except (KeyError, ET.ParseError) as exc:
            raise ValueError("This file is not a valid Word .docx package.") from exc

        for info in archive.infolist():
            name = info.filename
            if name.endswith("/") or name == "[Content_Types].xml" or "/_rels/" in name:
                continue
            extension = name.rsplit(".", 1)[-1].casefold() if "." in name else ""
            content_type = overrides.get(name, defaults.get(extension))
            category = (
                "media" if name.startswith("word/media/")
                else "word_xml" if name.startswith("word/") and name.endswith(".xml")
                else "word_part" if name.startswith("word/")
                else "package_part"
            )
            package_parts.append(PackagePartModel(name, content_type, info.file_size, category))
            if name.startswith("word/") and name.endswith(".xml"):
                try:
                    xml_roots.append((name, ET.fromstring(archive.read(name))))
                except ET.ParseError as exc:
                    if name == "word/document.xml":
                        raise ValueError("The main Word document XML is damaged.") from exc
                    warnings.append(f"Could not inspect XML part {name}; it is marked as unsupported.")

        for name in sorted(item for item in names if item.endswith(".rels")):
            source_part = _relationship_owner(name)
            try:
                root = ET.fromstring(archive.read(name))
            except ET.ParseError as exc:
                warnings.append(f"Could not parse relationship part {name}: {type(exc).__name__}.")
                continue
            for relation in root.findall(f"{{{_REL_NS}}}Relationship"):
                relation_id = relation.get("Id", "")
                target = relation.get("Target", "")
                external = relation.get("TargetMode", "").casefold() == "external"
                relationships.append(RelationshipModel(
                    source_part=source_part,
                    relationship_id=relation_id,
                    relationship_type=relation.get("Type", ""),
                    target=target,
                    target_part=None if external else _resolve_target(source_part, target),
                    is_external=external,
                ))
    return (
        tuple(package_parts),
        tuple(relationships),
        xml_roots,
        warnings,
    )


def _numbering_definitions(document) -> tuple[dict[int, int], dict[tuple[int, int], tuple[str | None, str | None]]]:
    numbering_part = document.part.numbering_part
    num_to_abstract: dict[int, int] = {}
    levels: dict[tuple[int, int], tuple[str | None, str | None]] = {}
    for num in numbering_part.element.findall(qn("w:num")):
        num_id = num.get(qn("w:numId"))
        abstract = num.find(qn("w:abstractNumId"))
        if num_id is not None and abstract is not None:
            num_to_abstract[int(num_id)] = int(abstract.get(qn("w:val")))
    for abstract in numbering_part.element.findall(qn("w:abstractNum")):
        abstract_id = abstract.get(qn("w:abstractNumId"))
        if abstract_id is None:
            continue
        for level in abstract.findall(qn("w:lvl")):
            level_value = level.get(qn("w:ilvl"))
            if level_value is None:
                continue
            num_format = level.find(qn("w:numFmt"))
            level_text = level.find(qn("w:lvlText"))
            levels[(int(abstract_id), int(level_value))] = (
                _xml_value(num_format, "w:val"),
                _xml_value(level_text, "w:val"),
            )
    return num_to_abstract, levels


def _numbering_info(paragraph: Paragraph, num_to_abstract, levels) -> NumberingInfo | None:
    source: Literal["paragraph", "style"] = "paragraph"
    properties = paragraph._p.pPr
    num_pr = properties.numPr if properties is not None else None
    try:
        paragraph_style = paragraph.style
    except KeyError:
        paragraph_style = None
    if num_pr is None:
        source = "style"
        style = paragraph_style
        while style is not None and num_pr is None:
            style_properties = style._element.pPr
            num_pr = style_properties.numPr if style_properties is not None else None
            style = style.base_style
    style_name = paragraph_style.name.casefold() if paragraph_style is not None else ""
    num_id_element = num_pr.numId if num_pr is not None else None
    level_element = num_pr.ilvl if num_pr is not None else None
    num_id = int(num_id_element.val) if num_id_element is not None else None
    level = int(level_element.val) if level_element is not None else 0
    number_format = level_text = None
    if num_id is not None:
        abstract_id = num_to_abstract.get(num_id)
        if abstract_id is not None:
            number_format, level_text = levels.get((abstract_id, level), (None, None))
    if number_format == "bullet" or "bullet" in style_name:
        kind: Literal["numbered", "bulleted", "unknown"] = "bulleted"
    elif num_id is not None or any(word in style_name for word in ("number", "list")):
        kind = "numbered"
    else:
        return None
    return NumberingInfo(kind, num_id, level if num_pr is not None else None,
                         number_format, level_text, source)


def _paragraph_properties(paragraph: Paragraph) -> dict:
    formatting = paragraph.paragraph_format
    line_spacing = formatting.line_spacing
    if hasattr(line_spacing, "emu"):
        line_spacing = float(line_spacing.emu)
    elif line_spacing is not None:
        line_spacing = float(line_spacing)
    rule = formatting.line_spacing_rule
    return {
        "alignment": paragraph.alignment.name.casefold() if paragraph.alignment is not None else None,
        "left_indent_emu": _as_emu(formatting.left_indent),
        "right_indent_emu": _as_emu(formatting.right_indent),
        "first_line_indent_emu": _as_emu(formatting.first_line_indent),
        "space_before_emu": _as_emu(formatting.space_before),
        "space_after_emu": _as_emu(formatting.space_after),
        "line_spacing_value": line_spacing,
        "line_spacing_rule": rule.name.casefold() if rule is not None else None,
        "page_break_before": formatting.page_break_before,
    }


def _make_hyperlinks(paragraph: Paragraph, document_id: str, part_name: str,
                     relation_lookup: dict[tuple[str, str], RelationshipModel]) -> tuple[HyperlinkInfo, ...]:
    result = []
    for element in paragraph._p.xpath(".//w:hyperlink"):
        relation_id = element.get(qn("r:id"))
        relation = relation_lookup.get((part_name, relation_id)) if relation_id else None
        text = "".join(node.text or "" for node in element.xpath(".//w:t"))
        result.append(HyperlinkInfo(
            _stable_id(document_id, part_name, _element_path(element), "hyperlink"),
            relation_id,
            relation.target if relation else element.get(qn("w:anchor")),
            text,
            relation.is_external if relation else (False if element.get(qn("w:anchor")) else None),
        ))
    return tuple(result)


class _BodyBuilder:
    def __init__(self, document, document_id: str,
                 relationship_lookup: dict[tuple[str, str], RelationshipModel]):
        self.document = document
        self.document_id = document_id
        self.part_name = _part_name(document.part.partname)
        self.relationship_lookup = relationship_lookup
        self.num_to_abstract, self.levels = _numbering_definitions(document)
        self.order = 0
        self.analysis_position = 0
        self.paragraph_ids_by_position: dict[int, str] = {}
        self.paragraphs_by_position: dict[int, ParagraphModel] = {}
        self.paragraph_id_by_path: dict[str, str] = {}
        self.paragraph_order_by_path: dict[str, int] = {}
        self.cell_id_by_path: dict[str, str] = {}
        self.top_level: list[ParagraphModel | TableModel] = []
        self.top_by_position: dict[int, ParagraphModel | TableModel] = {}

    def _paragraph(self, element, parent, *, source_position: int | None,
                   parent_table_id: str | None, parent_cell_id: str | None) -> ParagraphModel:
        paragraph = Paragraph(element, parent)
        path = _element_path(element)
        element_id = _stable_id(self.document_id, self.part_name, path, "paragraph")
        current_order = self.order
        self.order += 1
        try:
            style_name = paragraph.style.name
        except (KeyError, AttributeError):
            style_name = "Normal"
        breaks = tuple(
            break_node.get(qn("w:type")) or "page"
            for break_node in element.xpath(".//w:br")
        )
        if element.xpath(".//w:lastRenderedPageBreak"):
            breaks += ("rendered_page",)
        section_properties = element.pPr.sectPr if element.pPr is not None else None
        section_break_id = (
            _stable_id(self.document_id, self.part_name, _element_path(section_properties), "section")
            if section_properties is not None else None
        )
        model = ParagraphModel(
            element_id=element_id,
            order=current_order,
            source_position=source_position,
            source_part=self.part_name,
            xml_path=path,
            text=paragraph.text,
            style_name=style_name,
            numbering=_numbering_info(paragraph, self.num_to_abstract, self.levels),
            explicit_breaks=breaks,
            section_break_id=section_break_id,
            parent_table_id=parent_table_id,
            parent_cell_id=parent_cell_id,
            hyperlinks=_make_hyperlinks(paragraph, self.document_id, self.part_name,
                                        self.relationship_lookup),
            **_paragraph_properties(paragraph),
        )
        self.paragraph_id_by_path[path] = element_id
        self.paragraph_order_by_path[path] = current_order
        if source_position is not None:
            self.paragraph_ids_by_position[source_position] = element_id
            self.paragraphs_by_position[source_position] = model
        return model

    def _table(self, element, parent, *, source_position: int | None,
               parent_table_id: str | None, parent_cell_id: str | None) -> TableModel:
        table = Table(element, parent)
        path = _element_path(element)
        table_id = _stable_id(self.document_id, self.part_name, path, "table")
        current_order = self.order
        self.order += 1
        cells = []
        header_rows = []
        max_columns = 0
        for row_index, tr in enumerate(element.tr_lst):
            tr_properties = tr.trPr
            if tr_properties is not None and tr_properties.find(qn("w:tblHeader")) is not None:
                header_rows.append(row_index)
            column_index = 0
            for tc in tr.tc_lst:
                cell_path = _element_path(tc)
                cell_id = _stable_id(self.document_id, self.part_name, cell_path, "cell")
                self.cell_id_by_path[cell_path] = cell_id
                cell = _Cell(tc, table)
                tc_properties = tc.tcPr
                grid_span_value = _xml_value(
                    tc_properties.find(qn("w:gridSpan")) if tc_properties is not None else None,
                    "w:val",
                )
                grid_span = int(grid_span_value) if grid_span_value else 1
                h_merge = _xml_value(
                    tc_properties.find(qn("w:hMerge")) if tc_properties is not None else None,
                    "w:val",
                )
                v_merge = _xml_value(
                    tc_properties.find(qn("w:vMerge")) if tc_properties is not None else None,
                    "w:val",
                )
                if tc_properties is not None and tc_properties.find(qn("w:vMerge")) is not None and not v_merge:
                    v_merge = "continue"
                width_node = tc_properties.find(qn("w:tcW")) if tc_properties is not None else None
                width = int(width_node.get(qn("w:w"))) if width_node is not None and width_node.get(qn("w:w")) else None
                cell_elements = self._children(
                    tc, cell, source_position=None, parent_table_id=table_id, parent_cell_id=cell_id
                )
                cell_text = _elements_text(cell_elements)
                cells.append(TableCellModel(
                    element_id=cell_id,
                    row_index=row_index,
                    column_index=column_index,
                    grid_span=grid_span,
                    horizontal_merge=h_merge,
                    vertical_merge=v_merge,
                    width_twips=width,
                    text=cell_text,
                    elements=tuple(cell_elements),
                ))
                column_index += grid_span
            max_columns = max(max_columns, column_index)

        properties = element.tblPr
        style_node = properties.tblStyle if properties is not None else None
        style_id = style_node.val if style_node is not None else None
        style_name = style_id
        layout_node = properties.tblLayout if properties is not None else None
        width_node = properties.find(qn("w:tblW")) if properties is not None else None
        width = int(width_node.get(qn("w:w"))) if (
            width_node is not None and width_node.get(qn("w:w"))
        ) else None
        alignment_node = properties.jc if properties is not None else None
        alignment = alignment_node.val if alignment_node is not None else None
        grid = element.tblGrid
        grid_columns = len(grid.gridCol_lst) if grid is not None else 0
        return TableModel(
            element_id=table_id,
            order=current_order,
            source_position=source_position,
            source_part=self.part_name,
            xml_path=path,
            row_count=len(element.tr_lst),
            column_count=max(grid_columns, max_columns),
            cells=tuple(cells),
            style_name=style_name,
            layout=layout_node.type if layout_node is not None else None,
            width_twips=width,
            alignment=alignment,
            header_rows=tuple(header_rows),
            parent_table_id=parent_table_id,
            parent_cell_id=parent_cell_id,
        )

    def _children(self, container, parent, *, source_position: int | None,
                  parent_table_id: str | None, parent_cell_id: str | None) -> list:
        result = []
        for child in container.iterchildren():
            if child.tag == qn("w:p"):
                child_position = source_position
                if parent is self.document:
                    child_position = self.analysis_position
                    self.analysis_position += 1
                result.append(self._paragraph(
                    child, parent, source_position=child_position,
                    parent_table_id=parent_table_id, parent_cell_id=parent_cell_id,
                ))
            elif child.tag == qn("w:tbl"):
                child_position = source_position
                if parent is self.document:
                    child_position = self.analysis_position
                    self.analysis_position += 1
                result.append(self._table(
                    child, parent, source_position=child_position,
                    parent_table_id=parent_table_id, parent_cell_id=parent_cell_id,
                ))
        return result

    def build(self) -> tuple[ParagraphModel | TableModel, ...]:
        for element in self.document.element.body.iterchildren():
            if element.tag == qn("w:p"):
                self.top_by_position[self.analysis_position] = self._paragraph(
                    element, self.document, source_position=self.analysis_position,
                    parent_table_id=None, parent_cell_id=None,
                )
                self.analysis_position += 1
            elif element.tag == qn("w:tbl"):
                self.top_by_position[self.analysis_position] = self._table(
                    element, self.document, source_position=self.analysis_position,
                    parent_table_id=None, parent_cell_id=None,
                )
                self.analysis_position += 1
        self.top_level = [self.top_by_position[index] for index in sorted(self.top_by_position)]
        return tuple(self.top_level)


def _build_relationship_lookup(relationships: tuple[RelationshipModel, ...]) -> dict:
    return {(relation.source_part, relation.relationship_id): relation
            for relation in relationships}


def _content_type_lookup(parts: tuple[PackagePartModel, ...]) -> dict[str, str | None]:
    return {part.part_name: part.content_type for part in parts}


def _media_type(content_type: str | None, target: str | None) -> str | None:
    if content_type and "/" in content_type:
        return content_type.split("/", 1)[1]
    return Path(target).suffix.lstrip(".").casefold() if target else None


def _image_dimensions(data: bytes) -> tuple[int | None, int | None]:
    from docx.image.image import Image

    image = Image.from_blob(data)
    return image.px_width, image.px_height


def _ancestor(element, name: str, parents: dict | None = None):
    current = element
    while current is not None:
        if _local_name(current.tag) == name:
            return current
        current = _parent_of(current, parents)
    return None


def _scan_package_objects(
    path: Path,
    document_id: str,
    xml_roots: list[tuple[str, ET.Element]],
    package_parts: tuple[PackagePartModel, ...],
    relationships: tuple[RelationshipModel, ...],
    builder: _BodyBuilder,
) -> tuple[tuple[ImageModel, ...], tuple[StoryPartModel, ...], list[str]]:
    warnings: list[str] = []
    relation_lookup = _build_relationship_lookup(relationships)
    part_content_types = _content_type_lookup(package_parts)
    images: list[ImageModel] = []
    stories: list[StoryPartModel] = []

    with ZipFile(path) as archive:
        for part_name, root in xml_roots:
            local_part = _part_name(part_name)
            parent_map = {
                child: parent for parent in root.iter() for child in list(parent)
            }
            story_type = (
                "document" if local_part == "word/document.xml"
                else "header" if "/header" in local_part
                else "footer" if "/footer" in local_part
                else "footnotes" if local_part.endswith("/footnotes.xml")
                else "endnotes" if local_part.endswith("/endnotes.xml")
                else None
            )
            paragraph_ids = []
            paragraph_texts = []
            table_count = 0
            story_image_ids = []
            for element in root.iter():
                tag = _local_name(element.tag)
                xml_path = _element_path(element, parent_map)
                if tag == "tbl":
                    table_count += 1
                if tag == "p":
                    if story_type in {"header", "footer"}:
                        paragraph_id = _stable_id(document_id, local_part, xml_path, "paragraph")
                        paragraph_ids.append(paragraph_id)
                        paragraph_texts.append("".join(
                            node.text or "" for node in element.iter()
                            if _local_name(node.tag) == "t"
                        ))
                if tag == "blip":
                    relationship_id = (
                        element.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
                        or element.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}link")
                    )
                    relation = relation_lookup.get((local_part, relationship_id)) if relationship_id else None
                    target_part = relation.target_part if relation else None
                    content_type = part_content_types.get(target_part) if target_part else None
                    image_bytes = None
                    if target_part and target_part in archive.namelist():
                        image_bytes = archive.read(target_part)
                    pixel_width = pixel_height = None
                    status: Literal["inventoried", "partially_understood", "unsupported"] = "partially_understood"
                    if image_bytes:
                        try:
                            pixel_width, pixel_height = _image_dimensions(image_bytes)
                        except (ValueError, OSError):
                            status = "unsupported"
                            warnings.append(f"Image at {local_part}:{xml_path} was inventoried but its dimensions could not be decoded.")
                    else:
                        status = "unsupported"
                        warnings.append(f"Image at {local_part}:{xml_path} has no resolvable media relationship.")
                    drawing = _ancestor(element, "drawing", parent_map)
                    placement_node = next(
                        (candidate for candidate in (element, *_ancestors(element, parent_map))
                         if _local_name(candidate.tag) in {"inline", "anchor"}),
                        None,
                    )
                    extent = next(
                        (candidate for candidate in placement_node.iter()
                         if _local_name(candidate.tag) == "extent"),
                        None,
                    ) if placement_node is not None else None
                    placement = _local_name(placement_node.tag) if placement_node is not None else "unknown"
                    drawing_properties = []
                    if placement_node is not None:
                        for attribute in ("distT", "distB", "distL", "distR", "behindDoc",
                                          "relativeHeight", "layoutInCell", "allowOverlap"):
                            value = placement_node.get(attribute)
                            if value is not None:
                                drawing_properties.append((attribute, value))
                    drawing_path = (
                        _element_path(drawing, parent_map) if drawing is not None else xml_path
                    )
                    image_id = _stable_id(document_id, local_part, xml_path, "image")
                    paragraph = _ancestor(element, "p", parent_map)
                    paragraph_path = (
                        _element_path(paragraph, parent_map) if paragraph is not None else ""
                    )
                    paragraph_id = builder.paragraph_id_by_path.get(paragraph_path)
                    cell = _ancestor(element, "tc", parent_map)
                    cell_path = _element_path(cell, parent_map) if cell is not None else ""
                    cell_id = builder.cell_id_by_path.get(cell_path)
                    image = ImageModel(
                        element_id=image_id,
                        order=builder.paragraph_order_by_path.get(paragraph_path),
                        source_position=next(
                            (position for position, model in builder.paragraphs_by_position.items()
                             if model.element_id == paragraph_id),
                            None,
                        ),
                        source_part=local_part,
                        xml_path=drawing_path,
                        relationship_id=relationship_id,
                        target_part=target_part,
                        content_type=content_type,
                        image_type=_media_type(content_type, target_part),
                        pixel_width=pixel_width,
                        pixel_height=pixel_height,
                        drawing_width_emu=int(extent.get("cx")) if extent is not None and extent.get("cx") else None,
                        drawing_height_emu=int(extent.get("cy")) if extent is not None and extent.get("cy") else None,
                        placement=placement,
                        drawing_properties=tuple(drawing_properties),
                        paragraph_id=paragraph_id,
                        table_cell_id=cell_id,
                        preservation_status=status,
                    )
                    images.append(image)
                    if story_type in {"header", "footer"}:
                        story_image_ids.append(image_id)
            if story_type in {"header", "footer"}:
                related_ids = tuple(sorted(
                    relation.relationship_id for relation in relationships
                    if relation.target_part == local_part
                    and relation.relationship_type.endswith(f"/{story_type}")
                ))
                stories.append(StoryPartModel(
                    part_name=local_part,
                    story_type=story_type,
                    relationship_ids=related_ids,
                    paragraph_ids=tuple(paragraph_ids),
                    paragraph_texts=tuple(paragraph_texts),
                    table_count=table_count,
                    image_ids=tuple(story_image_ids),
                ))

    return tuple(images), tuple(stories), warnings


def _ancestors(element, parents: dict | None = None):
    current = _parent_of(element, parents)
    while current is not None:
        yield current
        current = _parent_of(current, parents)


def _metadata(document) -> DocumentMetadata:
    properties = document.core_properties

    def text_value(value) -> str | None:
        return value if isinstance(value, str) and value else None

    def date_value(value) -> str | None:
        return value.isoformat() if value is not None else None

    return DocumentMetadata(
        title=text_value(properties.title),
        subject=text_value(properties.subject),
        author=text_value(properties.author),
        keywords=text_value(properties.keywords),
        comments=text_value(properties.comments),
        category=text_value(properties.category),
        identifier=text_value(properties.identifier),
        language=text_value(properties.language),
        revision=text_value(properties.revision),
        created=date_value(properties.created),
        modified=date_value(properties.modified),
    )


def _section_models(document, document_id: str, builder: _BodyBuilder,
                    relationships: tuple[RelationshipModel, ...]) -> tuple[SectionModel, ...]:
    relation_lookup = _build_relationship_lookup(relationships)
    parts = []
    for section in document.sections:
        sectpr = section._sectPr
        path = _element_path(sectpr)
        section_id = _stable_id(document_id, builder.part_name, path, "section")
        parent = sectpr.getparent()
        boundary_paragraph_id = None
        boundary_position = None
        if parent is not None and _local_name(parent.tag) == "pPr":
            paragraph_element = parent.getparent()
            boundary_path = _element_path(paragraph_element)
            boundary_paragraph_id = builder.paragraph_id_by_path.get(boundary_path)
            boundary_position = next(
                (position for position, model in builder.paragraphs_by_position.items()
                 if model.element_id == boundary_paragraph_id),
                None,
            )

        references = []
        existing_variants = set()
        for ref_tag, story_type in (("w:headerReference", "header"), ("w:footerReference", "footer")):
            for reference in sectpr.findall(qn(ref_tag)):
                relation_id = reference.get(qn("r:id"))
                if not relation_id:
                    continue
                variant = reference.get(qn("w:type"), "default")
                existing_variants.add((story_type, variant))
                relation = relation_lookup.get((builder.part_name, relation_id))
                references.append(HeaderFooterReference(
                    story_type=story_type,  # type: ignore[arg-type]
                    variant=variant,
                    relationship_id=relation_id,
                    target_part=relation.target_part if relation else None,
                    linked_to_previous=False,
                ))
        if len(parts) > 0:
            prior_refs = {
                (ref.story_type, ref.variant)
                for ref in parts[-1].header_footer_references
            }
            for story_type in ("header", "footer"):
                variants = {"default", "first", "even"}
                for variant in variants:
                    if (story_type, variant) not in existing_variants and (story_type, variant) in prior_refs:
                        prior = next(
                            ref for ref in parts[-1].header_footer_references
                            if (ref.story_type, ref.variant) == (story_type, variant)
                        )
                        references.append(replace(prior, linked_to_previous=True))

        page_num = sectpr.find(qn("w:pgNumType"))
        page_format = page_num.get(qn("w:fmt")) if page_num is not None else None
        page_start = page_num.get(qn("w:start")) if page_num is not None else None
        orientation = section.orientation
        if orientation is None:
            orientation_name = None
        else:
            orientation_name = "landscape" if orientation == WD_ORIENT.LANDSCAPE else "portrait"
        page_width = _as_emu(section.page_width)
        page_height = _as_emu(section.page_height)
        parts.append(SectionModel(
            element_id=section_id,
            section_index=len(parts),
            start_element_id=None,
            end_element_id=boundary_paragraph_id,
            start_position=0,
            end_position=boundary_position,
            boundary_paragraph_id=boundary_paragraph_id,
            start_type=section.start_type.name.casefold() if section.start_type is not None else None,
            page_width_emu=page_width,
            page_height_emu=page_height,
            orientation=orientation_name,
            margin_top_emu=_as_emu(section.top_margin),
            margin_bottom_emu=_as_emu(section.bottom_margin),
            margin_left_emu=_as_emu(section.left_margin),
            margin_right_emu=_as_emu(section.right_margin),
            page_number_format=page_format,
            page_number_start=int(page_start) if page_start is not None else None,
            different_first_page=bool(sectpr.titlePg is not None),
            header_footer_references=tuple(references),
        ))

    updated = []
    previous_boundary = -1
    sorted_top = sorted(
        (position, element.element_id)
        for position, element in builder.top_by_position.items()
    )
    for index, section in enumerate(parts):
        boundary = section.end_position
        start_position = previous_boundary + 1
        start_element_id = next(
            (element_id for position, element_id in sorted_top if position >= start_position),
            None,
        )
        if boundary is not None:
            previous_boundary = boundary
        updated.append(replace(
            section,
            start_element_id=start_element_id,
            start_position=start_position,
        ))
    return tuple(updated)


def _classification_for_heading(heading, paragraph: ParagraphModel) -> Classification:
    style_match = _HEADING_STYLE.match(paragraph.style_name.strip())
    explicit = style_match is not None
    ambiguous = heading.uncertain or (not explicit and heading.confidence < 0.70)
    warnings = ("Heading candidate requires review.",) if ambiguous else ()
    return Classification(
        kind="heading",
        source="explicit" if explicit else "inferred",
        confidence=heading.confidence,
        signals=tuple(heading.reasons),
        ambiguous=ambiguous,
        warnings=warnings,
    )


def _apply_heading_classifications(builder: _BodyBuilder, structure):
    classified = {}
    candidates = list(structure.headings) + list(structure.needs_review)
    candidates.sort(key=lambda item: item.position)
    for heading in candidates:
        paragraph_id = builder.paragraph_ids_by_position.get(heading.position)
        paragraph = builder.paragraphs_by_position.get(heading.position)
        if paragraph_id is None or paragraph is None:
            continue
        classified[paragraph_id] = (
            heading,
            _classification_for_heading(heading, paragraph),
        )
        for position in heading.positions:
            other_id = builder.paragraph_ids_by_position.get(position)
            other = builder.paragraphs_by_position.get(position)
            if other_id is not None and other is not None:
                classified.setdefault(other_id, (heading, _classification_for_heading(heading, other)))
    for position, paragraph in list(builder.paragraphs_by_position.items()):
        record = classified.get(paragraph.element_id)
        if record:
            heading, classification = record
            updated = replace(paragraph, classification=classification, heading_level=heading.level)
            builder.paragraphs_by_position[position] = updated
            builder.paragraph_id_by_path[paragraph.xml_path] = updated.element_id
            if builder.top_by_position.get(position) is not None:
                builder.top_by_position[position] = updated
    return classified


def _heading_models(structure, builder: _BodyBuilder, classified) -> tuple[HeadingModel, ...]:
    candidates = list(structure.headings) + list(structure.needs_review)
    candidates.sort(key=lambda item: item.position)
    draft = []
    stack: list[tuple[int, str]] = []
    child_ids: dict[str, list[str]] = {}
    for heading in candidates:
        paragraph_id = builder.paragraph_ids_by_position.get(heading.position)
        paragraph = builder.paragraphs_by_position.get(heading.position)
        if paragraph_id is None or paragraph is None:
            continue
        classification = classified.get(paragraph_id, (None, None))[1]
        if classification is None:
            classification = _classification_for_heading(heading, paragraph)
        while stack and stack[-1][0] >= heading.level:
            stack.pop()
        parent_id = stack[-1][1] if stack and not heading.uncertain else None
        heading_id = _stable_id(
            builder.document_id, builder.part_name,
            paragraph.xml_path, "heading",
        )
        if parent_id:
            child_ids.setdefault(parent_id, []).append(heading_id)
        draft.append(HeadingModel(
            element_id=heading_id,
            paragraph_id=paragraph_id,
            text=heading.text,
            level=heading.level,
            parent_heading_id=parent_id,
            child_heading_ids=(),
            original_numbering=(
                _LEADING_NUMBER.match(heading.text).group(1)
                if _LEADING_NUMBER.match(heading.text) else None
            ),
            order=paragraph.order,
            source=classification.source,
            confidence=classification.confidence,
            ambiguous=classification.ambiguous,
            signals=classification.signals,
            warnings=classification.warnings,
        ))
        if not heading.uncertain:
            stack.append((heading.level, heading_id))
    return tuple(replace(item, child_heading_ids=tuple(child_ids.get(item.element_id, ())))
                 for item in draft)


def _caption_candidates(builder: _BodyBuilder) -> list[tuple[ParagraphModel, str, str | None, bool]]:
    candidates = []
    for paragraph in builder.paragraphs_by_position.values():
        match = _CAPTION.match(paragraph.text)
        style_is_caption = paragraph.style_name.casefold() == "caption"
        if match:
            label = match.group(1).casefold().replace(".", "")
            category = "figure" if label in {"figure", "fig"} else label
            candidates.append((paragraph, category, match.group(2), False))
        elif style_is_caption:
            candidates.append((paragraph, "other", None, True))
    return candidates


def _caption_models(builder: _BodyBuilder, images: tuple[ImageModel, ...],
                    top_level: tuple[ParagraphModel | TableModel, ...]):
    candidates = _caption_candidates(builder)
    top_by_position = {
        element.source_position: element for element in top_level
        if element.source_position is not None
    }
    image_by_position: dict[int, list[ImageModel]] = {}
    for image in images:
        if image.source_position is not None:
            image_by_position.setdefault(image.source_position, []).append(image)
    captions = []
    image_caption_map: dict[str, list[str]] = {}
    table_caption_map: dict[str, list[str]] = {}
    paragraph_caption_map: dict[str, Classification] = {}
    for paragraph, category, number, explicit_style in candidates:
        possible = []
        for position in (paragraph.source_position - 2, paragraph.source_position - 1,
                         paragraph.source_position + 1, paragraph.source_position + 2):
            if position is None:
                continue
            element = top_by_position.get(position)
            distance = abs(position - paragraph.source_position) if paragraph.source_position is not None else 99
            if category in {"figure", "plate", "other"}:
                possible.extend((image, distance) for image in image_by_position.get(position, ()))
            if category == "table" and isinstance(element, TableModel):
                possible.append((element, distance))
        warnings = []
        object_id = None
        relationship_confidence = 0.0
        if len(possible) == 1:
            target, distance = possible[0]
            object_id = target.element_id
            relationship_confidence = 0.9 if distance == 1 else 0.7
        elif len(possible) > 1:
            minimum = min(distance for _, distance in possible)
            nearest = [target for target, distance in possible if distance == minimum]
            if len(nearest) == 1:
                object_id = nearest[0].element_id
                relationship_confidence = 0.7 if minimum == 1 else 0.55
            else:
                warnings.append("More than one nearby object could match this caption.")
                relationship_confidence = 0.35
        else:
            warnings.append("No nearby compatible object was confidently associated with this caption.")
        caption_id = _stable_id(
            builder.document_id, paragraph.source_part, paragraph.xml_path, "caption",
        )
        source: Literal["explicit", "inferred"] = "explicit" if explicit_style else "inferred"
        confidence = 0.9 if explicit_style else 0.8
        caption = CaptionModel(
            element_id=caption_id,
            paragraph_id=paragraph.element_id,
            text=paragraph.text,
            category=category,  # type: ignore[arg-type]
            original_numbering=number,
            order=paragraph.order,
            source=source,
            confidence=confidence,
            associated_object_id=object_id,
            relationship_confidence=relationship_confidence,
            warnings=tuple(warnings),
        )
        captions.append(caption)
        paragraph_caption_map[paragraph.element_id] = Classification(
            kind="caption", source=source, confidence=confidence,
            signals=("caption style",) if explicit_style else ("caption label pattern",),
            ambiguous=relationship_confidence < 0.6,
            warnings=tuple(warnings),
        )
        if object_id and category == "table":
            table_caption_map.setdefault(object_id, []).append(caption_id)
        elif object_id:
            image_caption_map.setdefault(object_id, []).append(caption_id)
    return tuple(captions), image_caption_map, table_caption_map, paragraph_caption_map


def _inventory_other_objects(
    xml_roots: list[tuple[str, ET.Element]],
    document_id: str,
    relationships: tuple[RelationshipModel, ...],
) -> tuple[OtherObjectModel, ...]:
    result = []
    for part_name, root in xml_roots:
        local_part = _part_name(part_name)
        parent_map = {
            child: parent for parent in root.iter() for child in list(parent)
        }
        for order, element in enumerate(root.iter()):
            tag = _local_name(element.tag)
            if tag not in _OBJECT_TAGS:
                continue
            kind, status = _OBJECT_TAGS[tag]
            relation_ids = tuple(sorted(
                value for attribute, value in element.attrib.items()
                if attribute in _REL_ATTRS
            ))
            text = "".join(
                node.text or "" for node in element.iter()
                if _local_name(node.tag) == "t"
            )
            result.append(OtherObjectModel(
                element_id=_stable_id(
                    document_id, local_part, _element_path(element, parent_map), kind,
                ),
                kind=kind,
                status=status,
                source_part=local_part,
                xml_path=_element_path(element, parent_map),
                order=order,
                relationship_ids=relation_ids,
                text=text,
            ))
    return tuple(result)


def _associate_captions(elements: tuple[ParagraphModel | TableModel, ...],
                        captions: tuple[CaptionModel, ...],
                        images: tuple[ImageModel, ...]):
    image_caption_ids: dict[str, list[str]] = {}
    table_caption_ids: dict[str, list[str]] = {}
    caption_classifications = {}
    for caption in captions:
        caption_classifications[caption.paragraph_id] = Classification(
            kind="caption",
            source=caption.source,
            confidence=caption.confidence,
            signals=("caption style" if caption.source == "explicit" else "caption label pattern",),
            ambiguous=caption.relationship_confidence < 0.6,
            warnings=caption.warnings,
        )
        if caption.associated_object_id:
            if caption.category == "table":
                table_caption_ids.setdefault(caption.associated_object_id, []).append(caption.element_id)
            else:
                image_caption_ids.setdefault(caption.associated_object_id, []).append(caption.element_id)
    updated_images = tuple(
        replace(image, caption_ids=tuple(image_caption_ids.get(image.element_id, ())))
        for image in images
    )

    def update_element(element):
        if isinstance(element, ParagraphModel):
            classification = caption_classifications.get(element.element_id)
            return replace(element, classification=classification) if classification else element
        cells = []
        for cell in element.cells:
            nested = tuple(update_element(child) for child in cell.elements)
            cells.append(replace(cell, elements=nested))
        return replace(
            element,
            cells=tuple(cells),
            caption_ids=tuple(table_caption_ids.get(element.element_id, ())),
        )

    return tuple(update_element(element) for element in elements), updated_images


def _count_elements(elements: tuple[ParagraphModel | TableModel, ...]) -> tuple[int, int]:
    paragraphs = tables = 0
    for element in elements:
        if isinstance(element, ParagraphModel):
            paragraphs += 1
        else:
            tables += 1
            for cell in element.cells:
                nested_paragraphs, nested_tables = _count_elements(cell.elements)
                paragraphs += nested_paragraphs
                tables += nested_tables
    return paragraphs, tables


def _elements_text(elements: list | tuple) -> str:
    text = []
    for element in elements:
        if isinstance(element, ParagraphModel) and element.text:
            text.append(element.text)
        elif isinstance(element, TableModel):
            text.extend(cell.text for cell in element.cells if cell.text)
    return "\n".join(text)


def _docx_hash(path: Path) -> str:
    digest = sha256()
    with path.open("rb") as source:
        for chunk in iter(lambda: source.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def analyze_document(path: str | Path, *, original_filename: str | None = None) -> DocumentModel:
    """Build a deterministic model of a DOCX without saving or changing it."""
    source = Path(path)
    if source.suffix.casefold() != ".docx":
        raise ValueError("Please choose a .docx Word document.")
    if not source.is_file():
        raise FileNotFoundError(f"File not found: {source}")
    if source.stat().st_size == 0:
        raise ValueError("The .docx file is empty (0 bytes).")
    document_id = _docx_hash(source)
    warnings: list[str] = []
    try:
        document = Document(str(source))
        package_parts, relationships, xml_roots, package_warnings = _inventory_package(source)
    except (BadZipFile, PackageNotFoundError, OSError, KeyError, ET.ParseError) as exc:
        raise ValueError(
            "This file could not be opened as a Word document. It may be empty, damaged, or password-protected."
        ) from exc
    warnings.extend(package_warnings)
    relation_lookup = _build_relationship_lookup(relationships)
    builder = _BodyBuilder(document, document_id, relation_lookup)
    elements = builder.build()
    images, stories, package_object_warnings = _scan_package_objects(
        source, document_id, xml_roots, package_parts, relationships, builder,
    )
    warnings.extend(package_object_warnings)

    from app.analysis.heading_detector import detect_structure

    structure = detect_structure(source)
    classified = _apply_heading_classifications(builder, structure)
    headings = _heading_models(structure, builder, classified)
    captions, _, _, _ = _caption_models(builder, images, elements)
    elements, images = _associate_captions(elements, captions, images)

    sections = _section_models(document, document_id, builder, relationships)
    body_paragraph_count, body_table_count = _count_elements(elements)
    metadata = _metadata(document)
    first_section = sections[0] if sections else None
    info = DocumentInformation(
        document_id=document_id,
        original_filename=original_filename or source.name,
        page_width_emu=first_section.page_width_emu if first_section else None,
        page_height_emu=first_section.page_height_emu if first_section else None,
        orientation=first_section.orientation if first_section else None,
        margin_top_emu=first_section.margin_top_emu if first_section else None,
        margin_bottom_emu=first_section.margin_bottom_emu if first_section else None,
        margin_left_emu=first_section.margin_left_emu if first_section else None,
        margin_right_emu=first_section.margin_right_emu if first_section else None,
        section_count=len(sections),
        paragraph_count=body_paragraph_count,
        table_count=body_table_count,
        image_count=len(images),
        metadata=metadata,
    )
    other_objects = _inventory_other_objects(xml_roots, document_id, relationships)
    return DocumentModel(
        info=info,
        elements=elements,
        headings=headings,
        captions=captions,
        sections=sections,
        images=images,
        stories=stories,
        relationships=relationships,
        package_parts=package_parts,
        other_objects=other_objects,
        warnings=tuple(warnings),
    )


build_document_model = analyze_document
