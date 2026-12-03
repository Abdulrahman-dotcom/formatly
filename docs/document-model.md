# DOCX Document Model

## Purpose

`app.analysis.document_model` provides a read-only structural inventory for a DOCX
package. It is separate from heading detection and formatting. Calling
`analyze_document(path)` opens the source for inspection only and never saves a
changed package.

## Public API

- `DocumentModel`: document-level model and its ordered top-level elements.
- `DocumentInformation`: document identity, filename, geometry, counts, metadata,
  and processing warnings.
- `ParagraphModel`: text, style, numbering, alignment, indentation, spacing,
  breaks, heading/caption classification, hyperlinks, and stable identity.
- `HeadingModel`: heading text, level, parent/children, source, confidence,
  ambiguity, signals, and warnings.
- `TableModel` / `TableCellModel`: dimensions, styles, layout, merged cells,
  header rows, and nested cell content.
- `ImageModel`: relationship, media target/type, dimensions, anchor type,
  paragraph/cell association, caption association, and preservation status.
- `CaptionModel`: figure/table/plate/other category, numbering, associated
  object, position, and relationship confidence.
- `SectionModel`: section boundaries and geometry, headers/footers, and page
  numbering properties.
- `PackagePartModel` / `RelationshipModel`: package inventory and resolved
  relationships.
- `StoryModel`: header, footer, footnote, or endnote story parts.
- `OtherObjectModel`: inventoried complex or unsupported Word objects.

`DocumentModel.to_dict()` returns a JSON-serializable snapshot. Dataclasses are
frozen and tuples are used for collections.

## Identity strategy

Every modeled element has a snapshot-relative stable identity. The identity is a
deterministic SHA-256-derived key built from:

1. the source package SHA-256;
2. the XML package part name;
3. the element's structural XML path; and
4. the element kind.

The package hash makes IDs unique to one source snapshot and prevents collisions
with different package versions. The structural path distinguishes repeated
paragraph text and repeated headings. It also distinguishes table cells and
drawings inside the same table or paragraph. Paragraph/table positions, while
retained separately, are not used as the only identity.

This strategy is deterministic for an unchanged package. Reordering or inserting
an element may change descendant structural paths and therefore descendant IDs;
no cross-version identity matching is attempted in Phase 2.

## Explicit facts and inferred classifications

Paragraph and heading classifications distinguish explicit Word facts from
inferred detector results:

- `explicit`: a built-in Heading or Caption style, or a directly accessible Word
  fact such as alignment or numbering.
- `inferred`: the existing heading/caption rules infer the classification.

The model retains confidence, signals, and ambiguity/warning fields for inferred
items. Low-confidence or review-required heading candidates are marked ambiguous
instead of being forced into a reliable hierarchy.

## Relationships and ordering

Top-level body elements retain `source_position` and `order`. Table cells retain
row/column indexes and nested element order. Heading parent/child relationships
are represented by element IDs. Captions use IDs to associate with nearby images
or tables. Package relationships use source and target identifiers and parts.

## Package inventory

The implementation scans the DOCX ZIP, content types, relationship parts, main
document XML, headers, footers, numbering, styles, footnotes, and endnotes.
Supported relationship targets are resolved where possible. Package warnings are
added instead of silently treating unreadable package parts as absent.

## Support status

- Supported: paragraphs, top-level tables, heading styles and rule-based
  heading/caption candidates, numbering, alignment, spacing, dimensions,
  relationships, hyperlinks, images, headers/footers, and section geometry.
- Partially understood: merged/continued table cells, inline/anchored drawing
  metadata, caption adjacency, text boxes, footnotes, endnotes, SmartArt, and
  embedded package relationships.
- Unsupported or inventoried only: equations, content controls, comments,
  tracked changes, fields, embedded objects, and complex Word elements that
  cannot be mapped safely to typed dataclasses.

Unsupported objects remain in `other_objects` with an object kind and processing
status. This inventory does not extract or preserve every object payload.

## Known limitations

- It is a structural snapshot, not a lossless DOCX parser or round-trip model.
- Stable IDs are snapshot-relative; no semantic cross-document identity matching
  exists.
- Table merge inventory depends on WordprocessingML merge properties.
- Hyperlink text and relationships are inventoried; text edits are not made.
- Drawing pixel dimensions may be unavailable or may reflect package metadata
  rather than original source resolution.
- Caption association is adjacency-based and includes a confidence score.
- Section boundaries map to content in the body but may not represent every
  Word XML edge case.
- Password-protected, encrypted, or malformed DOCX packages can be reported only
  through a clear validation error.
- Unsupported XML features are inventoried, not interpreted or reconstructed.

## Future phase consumption

Future formatting phases should consume the model only after a separate validation
step confirms the model matches the source. Phase 3 should add typed template
consumers without mutating `document_model.py` data in the analysis pass. Phase 4
and later phases may use the explicit/inferred classifications and confidence
warnings to decide when to format, ask for review, or preserve an ambiguous
element unchanged.
