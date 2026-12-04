"""Rule-based heading detection and command-line report generation."""
from __future__ import annotations

import argparse
import json
import re
from pathlib import Path

from app.analysis.reader import read_document
from app.analysis.structure import Block, DocumentStructure, Heading, Section

FRONT = {
    "cover page", "title page", "certification", "approval", "declaration", "dedication",
    "acknowledgement", "acknowledgements", "acknowledgment", "acknowledgments", "abstract",
    "table of contents", "contents", "list of figures", "list of tables", "list of plates", "list of abbreviation",
    "list of abbreviations",
}
TYPED_CONTENT_SECTIONS = {"table of contents", "contents", "list of figures", "list of tables", "list of plates"}
BACK = {"references", "bibliography", "appendix", "appendices"}
CHAPTER = re.compile(r"^chapter\s+(?:\d+|one|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|[ivxlcdm]+)\b", re.I)
NUMBERED = re.compile(r"^(\d+(?:\.\d+){0,2})\.?\s+\S")
BARE_LIST_NUMBER = re.compile(r"^\d+\.\s+\S")
CAPTION = re.compile(r"^(figure|table)\s+\d+(?:\.\d+)*\s*[:.\-]", re.I)
TYPED_PAGE_NUMBER = re.compile(r"(?:\d+|[.\t ]+[ivxlcdm]+)$", re.I)
TYPED_NUMBERED_ENTRY = re.compile(r"^\d+(?:\.\d+){0,2}\s*[:;.\-]?\s*\S")
SIGNATURE_FIELD = re.compile(r"\bsignature\b|_{2,}|\bdate\b\s*(?:[:_]|$)", re.I)
FIELD_LABEL_END = re.compile(r"[:;]\s*$")
SENTENCE_END = re.compile(r"[.!?][\"')\]]*$")
CHAPTER_MARKER = re.compile(r"^chapter\s+(?:\d+|one|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|[ivxlcdm]+)\s*[:.\-]?\s*$", re.I)
APPENDIX = re.compile(r"^appendix(?:\s+(?:[a-z]|\d+))?(?:\s*:\s*.*|\s+.+)?$", re.I)
SENTENCE_VERB = re.compile(r"\b(?:shall|will|would|can|could|may|might|must|is|are|was|were|be|been|being|has|have|had|does|do|did|requires?|allows?|provides?|ensures?|contains?|includes?|uses?|means?)\b", re.I)
MONTH = re.compile(r"\b(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:tember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\b", re.I)


def is_typed_page_entry(text: str) -> bool:
    """Return whether a short paragraph ends in a printed page number."""
    value = text.strip()
    return len(value.split()) <= 25 and bool(TYPED_PAGE_NUMBER.search(value))


def heading_level(text: str) -> int | None:
    """Return heading depth from common academic numbering patterns."""
    if BARE_LIST_NUMBER.match(text.strip()):
        return None
    match = NUMBERED.match(text.strip())
    if match:
        number = match.group(1)
        if number.count(".") == 1 and number.endswith(".0"):
            return 1
        return min(number.count(".") + 1, 3)
    if CHAPTER.match(text.strip()):
        return 1
    return None


def _section_kind(text: str, keywords: set[str]) -> str | None:
    """Match a short paragraph that consists only of a known section label."""
    value = text.strip()
    value = value[:-1].rstrip() if value.endswith(":") else value
    folded = value.casefold()
    if folded in keywords:
        return folded
    if "appendix" in keywords and APPENDIX.fullmatch(value):
        return "appendix"
    return None


def _heading_style(style_name: str) -> bool:
    return bool(re.match(r"heading\s*[1-9]", style_name, re.I))


def _section_numbered(text: str) -> bool:
    match = NUMBERED.match(text.strip())
    return bool(match and "." in match.group(1))


def _sentence_not_heading(text: str) -> bool:
    words = text.split()
    # Full prose sentences are not headings, even when a sentence happens to
    # be bold for emphasis. Word heading styles remain an explicit override.
    return len(words) >= 6 and bool(SENTENCE_END.search(text)) and bool(SENTENCE_VERB.search(text))


def _date_like_title(text: str) -> bool:
    return bool(MONTH.search(text) and re.search(r"\d", text))


def _is_field_label(block: dict, following: dict | None) -> bool:
    text = block["text"].strip()
    if (not FIELD_LABEL_END.search(text) or block["word_count"] > 6
            or NUMBERED.match(text) or CHAPTER.match(text)
            or _heading_style(block.get("style_name", ""))):
        return False
    if following is None:
        return False
    style_name = following.get("style_name", "").casefold()
    return bool(following.get("numbered")
                or style_name.startswith(("list", "bullet", "number"))
                or following.get("word_count", 0) <= 16)


def _numbered_list_positions(blocks: list[dict]) -> set[int]:
    """Find consecutive explicit 1. / 2. paragraph runs and exclude the run."""
    positions: set[int] = set()
    run: list[int] = []
    for block in blocks + [{"kind": "end", "text": ""}]:
        if block.get("kind") == "paragraph" and BARE_LIST_NUMBER.match(block.get("text", "").strip()):
            run.append(block["position"])
            continue
        if len(run) >= 2:
            positions.update(run)
        run = []
    return positions


def _typed_contents_positions(blocks: list[dict]) -> set[int]:
    positions: set[int] = set()
    for index, block in enumerate(blocks):
        if block["kind"] != "paragraph":
            continue
        section_kind = _section_kind(block["text"], TYPED_CONTENT_SECTIONS)
        if section_kind is None:
            continue
        is_contents = section_kind == "table of contents"
        found_page_entry = False
        for candidate_index, candidate in enumerate(blocks[index + 1:], index + 1):
            if candidate["kind"] != "paragraph":
                break
            text = candidate["text"].strip()
            if not text:
                continue
            if is_typed_page_entry(text):
                positions.add(candidate["position"])
                found_page_entry = True
                continue
            if (is_contents and found_page_entry
                    and (CHAPTER.match(text) or TYPED_NUMBERED_ENTRY.match(text))):
                positions.add(candidate["position"])
                continue
            if candidate["word_count"] > 25:
                break
            next_paragraph = next(
                (item for item in blocks[candidate_index + 1:]
                 if item["kind"] == "paragraph" and item["text"].strip()),
                None,
            )
            has_heading_signal = (
                _heading_style(candidate.get("style_name", ""))
                or candidate.get("bold") or candidate.get("all_caps")
                or candidate.get("centered")
            )
            if (has_heading_signal and next_paragraph
                    and next_paragraph["word_count"] >= 16):
                break
            section_kind = _section_kind(text, TYPED_CONTENT_SECTIONS)
            if section_kind and (_heading_style(candidate.get("style_name", ""))
                                 or candidate.get("all_caps")):
                break
    return positions


def detect_structure(path: str | Path) -> DocumentStructure:
    raw = read_document(path)
    paragraphs = [b for b in raw if b["kind"] == "paragraph" and b["text"]]
    sizes = [b["font_size"] for b in paragraphs if b["font_size"]]
    if sizes:
        from collections import Counter
        body_size = Counter(sizes).most_common(1)[0][0]
    else:
        body_size = None
    result = DocumentStructure()
    result.blocks = [Block(kind=b["kind"], text=b["text"], position=b["position"],
                           facts={k: v for k, v in b.items() if k not in ("kind", "text", "position")}) for b in raw]
    usable = [b for b in raw if b["kind"] == "paragraph" and b["text"]]
    front_positions = [block["position"] for block in usable
                       if _section_kind(block["text"], FRONT)]
    typed_contents_positions = _typed_contents_positions(raw)
    chapter_positions = [block["position"] for block in usable
                         if CHAPTER.match(block["text"])
                         and block["position"] not in typed_contents_positions]
    anchor_positions = front_positions + chapter_positions
    if not anchor_positions:
        anchor_positions = [block["position"] for block in usable
                            if _heading_style(block.get("style_name", ""))]
    first_content = min(anchor_positions, default=None)
    cover_prefix = [block for block in usable
                    if first_content is not None and block["position"] < first_content]

    # A picture-only first paragraph is not a title candidate; the first
    # prominent textual line on the cover can still be selected.
    if front_positions or chapter_positions:
        title_prefix = cover_prefix
    else:
        title_prefix = []
        for block in usable:
            if CHAPTER.match(block["text"]):
                break
            title_prefix.append(block)
    title_candidates = []
    for block in title_prefix:
        text = block["text"].strip()
        if (block["word_count"] > 15 or NUMBERED.match(text) or CHAPTER.match(text)
                or _section_kind(text, FRONT) or _section_kind(text, BACK)
                or CAPTION.match(text) or _date_like_title(text)):
            continue
        larger = bool(body_size and block["font_size"] and block["font_size"] > body_size)
        centered = block["centered"]
        if not (centered or larger or block["bold"] or block["style_name"].lower() == "title"):
            continue
        score = (2 if centered else 0) + (2 if larger else 0) + (1 if block["bold"] else 0)
        if block["style_name"].lower() == "title":
            score += 2
        title_candidates.append((score, block["position"], block))
    title_position = None
    if title_candidates:
        _, title_position, title_block = max(title_candidates, key=lambda item: (item[0], -item[1]))
        result.title = title_block["text"]
    cover_positions = {block["position"] for block in cover_prefix
                       if not _section_numbered(block["text"])}
    result.cover_page_lines = [line for block in cover_prefix
                               if block["position"] != title_position
                               and not _section_numbered(block["text"])
                               for line in block["text"].splitlines()]
    result.cover_lines = len(result.cover_page_lines)
    # A marker and its immediately following centered/bold short title are one
    # logical heading. Both source paragraph positions remain attached.
    merged_chapters: dict[int, tuple[str, list[int]]] = {}
    consumed: set[int] = set()
    numbered_list_positions = _numbered_list_positions(raw)
    first_certification = min(
        (block["position"] for block in usable
         if _section_kind(block["text"], FRONT) == "certification"),
        default=None,
    )
    first_body_chapter = min(chapter_positions, default=None)
    for index, block in enumerate(raw):
        if block["kind"] != "paragraph" or not block["text"].strip() or not CHAPTER_MARKER.fullmatch(block["text"].strip()):
            continue
        following = next((candidate for candidate in raw[index + 1:]
                          if candidate["kind"] == "paragraph" and candidate["text"].strip()), None)
        has_no_number = not NUMBERED.match(following["text"].strip()) if following else False
        title_looks_chapter_like = bool(following and (following.get("all_caps") or
                                                       (block.get("centered") and following.get("centered"))))
        if (following and following["word_count"] <= 8 and has_no_number
                and title_looks_chapter_like):
            merged_chapters[block["position"]] = (f"{block['text'].strip()}: {following['text'].strip()}",
                                                   [block["position"], following["position"]])
            consumed.add(following["position"])
    for idx, block in enumerate(raw):
        text = block["text"].strip()
        if not text:
            continue
        if (block["kind"] == "paragraph" and block["position"] not in typed_contents_positions
                and CAPTION.match(text)):
            result.captions.append(Block("caption", text, block["position"], {"caption_type": CAPTION.match(text).group(1).lower()}))
        front_kind = _section_kind(text, FRONT) if block["kind"] == "paragraph" else None
        back_kind = _section_kind(text, BACK) if block["kind"] == "paragraph" else None
        if front_kind:
            result.front_matter.append(Section(text, front_kind, block["position"]))
        if back_kind:
            result.back_matter.append(Section(text, back_kind, block["position"]))
        if block["position"] in typed_contents_positions:
            continue
        if block["kind"] != "paragraph" or block.get("in_table"):
            continue
        if block["position"] in cover_positions:
            continue
        if block["position"] in consumed:
            continue
        if block["position"] in numbered_list_positions and not _heading_style(block.get("style_name", "")):
            continue
        if block["position"] == title_position:
            continue
        if front_kind or back_kind or CAPTION.match(text):
            continue
        facts = block
        merged = merged_chapters.get(block["position"])
        detected_text = merged[0] if merged else text
        numbering = heading_level(text)
        style_name = facts.get("style_name", "")
        is_heading_style = _heading_style(style_name) or style_name.lower() == "title"
        if (BARE_LIST_NUMBER.match(text) and not is_heading_style and not facts.get("bold")):
            continue
        if (_sentence_not_heading(text) and not is_heading_style
                and (not facts.get("bold") or len(text.split()) >= 12)):
            continue
        if (facts.get("numbered") or style_name.lower().startswith(("list", "bullet", "number"))) and SENTENCE_END.search(text):
            continue
        short = facts["word_count"] <= 15
        no_period = not SENTENCE_END.search(text)
        next_block = next((b for b in raw[idx + 1:] if b["kind"] == "paragraph" and b["text"].strip()), None)
        if SIGNATURE_FIELD.search(text):
            continue
        if _is_field_label(block, next_block):
            continue
        if (first_certification is not None and first_body_chapter is not None
                and first_certification < block["position"] < first_body_chapter
                and block["word_count"] <= 6 and not NUMBERED.match(text)
                and not _heading_style(block.get("style_name", ""))):
            continue
        followed = bool(next_block and next_block["word_count"] >= 16)
        score, reasons = 0.0, []
        if is_heading_style:
            score += .50; reasons.append("uses Word heading/title style")
        if numbering:
            score += .45; reasons.append("matches academic chapter/numbering pattern")
        if short:
            score += .16; reasons.append("short (15 words or fewer)")
        if no_period:
            score += .08; reasons.append("does not end with sentence punctuation")
        if facts.get("bold"):
            score += .25; reasons.append("bold text")
        if facts.get("all_caps"):
            score += .22; reasons.append("all caps")
        if facts.get("centered"):
            score += .10; reasons.append("centred paragraph")
        if body_size and facts.get("font_size") and facts["font_size"] > body_size:
            score += .18; reasons.append("larger than the most common body font size")
        if followed:
            score += .12; reasons.append("followed by a longer body paragraph")
        # Short bold labels and short all-caps labels are strong heading cues.
        # Keep sentence-like emphasis below this promotion path.
        if short and no_period and facts.get("bold"):
            score = max(score, .60)
            if followed:
                score = max(score, .65)
            reasons.append("short bold heading label")
        if short and no_period and facts.get("all_caps"):
            score = max(score, .60)
            reasons.append("short all-caps heading label")
        score = min(score, 1.0)
        if score < .40:
            continue
        if merged:
            level = 1
            score = max(score, .60)
            reasons.append("chapter marker merged with following title line")
        elif numbering:
            level = numbering
        elif is_heading_style:
            m = re.search(r"(\d+)$", style_name)
            level = min(int(m.group(1)), 3) if m else 1
        else:
            level = 2 if facts.get("font_size") and body_size and facts["font_size"] > body_size else 1
        heading = Heading(detected_text, level, facts["position"], round(score, 2), reasons, score < .60,
                          merged[1] if merged else [facts["position"]])
        if score < .60:
            result.needs_review.append(heading)
        else:
            result.headings.append(heading)
    raw_by_position = {block["position"]: block for block in raw}
    has_explicit_chapters = any(CHAPTER.match(heading.text) for heading in result.headings)
    result.chapters = [
        heading for heading in result.headings
        if heading.level == 1 and (
            CHAPTER.match(heading.text)
            or not has_explicit_chapters
            and any(b["position"] == heading.position and _heading_style(b.get("style_name", ""))
                    for b in raw)
        )
    ]
    if result.chapters:
        previous: Heading | None = None
        for heading in result.headings:
            facts = raw_by_position.get(heading.position, {})
            style_name = facts.get("style_name", "")
            explicit_level = heading_level(heading.text)
            if CHAPTER.match(heading.text) or _heading_style(style_name) and style_name.lower().endswith("1"):
                heading.level = 1
            elif explicit_level:
                heading.level = explicit_level
            elif _heading_style(style_name):
                match = re.search(r"(\d+)$", style_name)
                heading.level = min(int(match.group(1)), 3) if match else 2
            else:
                previous_facts = raw_by_position.get(previous.position, {}) if previous else {}
                previous_size = previous_facts.get("font_size") if previous_facts else None
                current_size = facts.get("font_size")
                is_smaller = bool(previous and previous.level == 2 and previous_size and current_size
                                  and current_size < previous_size)
                heading.level = 3 if previous and previous.level == 2 and (facts.get("italic") or is_smaller) else 2
            previous = heading
    # With neither chapter headings nor numbered headings, rank distinct visual looks.
    has_numbered_headings = any(heading_level(h.text) for h in result.headings)
    if not result.chapters and not has_numbered_headings and result.headings:
        looks = sorted({(next((b.get("font_size") for b in raw if b["position"] == h.position), None) or 0,
                         bool(next((b.get("bold") for b in raw if b["position"] == h.position), False)),
                         bool(next((b.get("all_caps") for b in raw if b["position"] == h.position), False)))
                        for h in result.headings}, reverse=True)
        levels = {look: min(rank + 1, 3) for rank, look in enumerate(looks)}
        for heading in result.headings:
            facts = next(b for b in raw if b["position"] == heading.position)
            look = (facts.get("font_size") or 0, bool(facts.get("bold")), bool(facts.get("all_caps")))
            heading.level = levels[look]
    return result


def build_report(structure: DocumentStructure) -> str:
    counts = {level: sum(h.level == level for h in structure.headings) for level in (1, 2, 3)}
    cover_noun = "line" if structure.cover_lines == 1 else "lines"
    lines = ["Formatly structure report", f"Title: {structure.title or 'Not detected'}",
             f"Chapters: {len(structure.chapters)}", f"Headings: level 1: {counts[1]}, level 2: {counts[2]}, level 3: {counts[3]}",
             f"Cover page: {structure.cover_lines} {cover_noun}",
             "Front matter: " + (", ".join(s.title for s in structure.front_matter) or "none found"),
             "Back matter: " + (", ".join(s.title for s in structure.back_matter) or "none found"),
             f"Figures/tables: {len(structure.captions)} captions"]
    uncertain = structure.needs_review
    lines.append("Needs review:")
    lines.extend(f"- {h.text}: {', '.join(h.reasons) or 'weak heading signals'} (confidence {h.confidence:.2f})" for h in uncertain)
    if not uncertain:
        lines.append("- none")
    return "\n".join(lines)


def build_debug_listing(structure: DocumentStructure) -> str:
    """Format optional per-item diagnostics without changing the regular report."""
    lines = ["Detected headings:"]
    if structure.headings:
        lines.extend(f"L{heading.level} | {heading.confidence:.2f} | {heading.text} | "
                     f"{', '.join(heading.reasons) or 'no recorded reasons'}"
                     for heading in structure.headings)
    else:
        lines.append("- none")
    lines.append("Cover page lines:")
    lines.extend(f"- {line}" for line in structure.cover_page_lines)
    if not structure.cover_page_lines:
        lines.append("- none")
    lines.append("Needs review:")
    lines.extend(f"- {heading.text} | {heading.confidence:.2f} | "
                 f"{', '.join(heading.reasons) or 'no recorded reasons'}"
                 for heading in structure.needs_review)
    if not structure.needs_review:
        lines.append("- none")
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Detect headings in a .docx project write-up")
    parser.add_argument("document", type=Path)
    parser.add_argument("--list", action="store_true", dest="list_items",
                        help="list each detected heading, cover line, and needs-review item")
    args = parser.parse_args(argv)
    try:
        structure = detect_structure(args.document)
    except (ValueError, OSError) as exc:
        parser.error(str(exc))
    output_dir = Path(__file__).resolve().parents[2] / "storage" / "outputs"
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / f"{args.document.stem}.json"
    output_path.write_text(json.dumps(structure.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8")
    print(build_report(structure))
    if args.list_items:
        print(build_debug_listing(structure))
    print(f"JSON written to: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
