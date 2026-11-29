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
    "table of contents", "list of figures", "list of tables", "list of abbreviation",
    "list of abbreviations",
}
BACK = {"references", "bibliography", "appendix", "appendices"}
CHAPTER = re.compile(r"^chapter\s+(?:\d+|one|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|[ivxlcdm]+)\b", re.I)
NUMBERED = re.compile(r"^(\d+(?:\.\d+){0,2})\.?\s+\S")
CAPTION = re.compile(r"^(figure|table)\s+\d+(?:\.\d+)*\s*[:.\-]", re.I)
SENTENCE_END = re.compile(r"[.!?][\"')\]]*$")


def heading_level(text: str) -> int | None:
    """Return heading depth from common academic numbering patterns."""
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
    if len(value.split()) > 5:
        return None
    value = value[:-1].rstrip() if value.endswith(":") else value
    return value.casefold() if value.casefold() in keywords else None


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
    # The title is selected from early content before the first chapter heading.
    # This also prevents a styled or visually prominent title becoming a heading.
    before_chapter = []
    for block in usable:
        if heading_level(block["text"]) == 1 or CHAPTER.match(block["text"]):
            break
        before_chapter.append(block)
    title_candidates = []
    for block in before_chapter:
        text = block["text"].strip()
        if block["word_count"] > 15 or _section_kind(text, FRONT) or _section_kind(text, BACK) or CAPTION.match(text):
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
    for idx, block in enumerate(raw):
        text = block["text"].strip()
        if not text:
            continue
        if block["kind"] == "paragraph" and CAPTION.match(text):
            result.captions.append(Block("caption", text, block["position"], {"caption_type": CAPTION.match(text).group(1).lower()}))
        front_kind = _section_kind(text, FRONT) if block["kind"] == "paragraph" else None
        back_kind = _section_kind(text, BACK) if block["kind"] == "paragraph" else None
        if front_kind:
            result.front_matter.append(Section(text, front_kind, block["position"]))
        if back_kind:
            result.back_matter.append(Section(text, back_kind, block["position"]))
        if block["kind"] != "paragraph" or block.get("in_table"):
            continue
        if block["position"] == title_position:
            continue
        if front_kind or back_kind or CAPTION.match(text):
            continue
        facts = block
        numbering = heading_level(text)
        style_name = facts.get("style_name", "")
        is_heading_style = bool(re.match(r"heading\s*[1-9]", style_name, re.I)) or style_name.lower() == "title"
        if (facts.get("numbered") or style_name.lower().startswith(("list", "bullet", "number"))) and SENTENCE_END.search(text):
            continue
        short = facts["word_count"] <= 15
        no_period = not SENTENCE_END.search(text)
        next_block = next((b for b in raw[idx + 1:] if b["kind"] == "paragraph" and b["text"].strip()), None)
        followed = bool(next_block and next_block["word_count"] >= 16)
        score, reasons = 0.0, []
        if is_heading_style:
            score += .50; reasons.append("uses Word heading/title style")
        if numbering:
            score += .42; reasons.append("matches academic chapter/numbering pattern")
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
        score = min(score, 1.0)
        if score < .40:
            continue
        if numbering:
            level = numbering
        elif is_heading_style:
            m = re.search(r"(\d+)$", style_name)
            level = min(int(m.group(1)), 3) if m else 1
        else:
            level = 2 if facts.get("font_size") and body_size and facts["font_size"] > body_size else 1
        heading = Heading(text, level, facts["position"], round(score, 2), reasons, score < .60)
        result.headings.append(heading)
    result.chapters = [heading for heading in result.headings if heading.level == 1 and (heading_level(heading.text) == 1 or heading.text.lower().startswith("chapter "))]
    return result


def build_report(structure: DocumentStructure) -> str:
    counts = {level: sum(h.level == level for h in structure.headings) for level in (1, 2, 3)}
    lines = ["Formatly structure report", f"Title: {structure.title or 'Not detected'}",
             f"Chapters: {len(structure.chapters)}", f"Headings: level 1: {counts[1]}, level 2: {counts[2]}, level 3: {counts[3]}",
             "Front matter: " + (", ".join(s.title for s in structure.front_matter) or "none found"),
             "Back matter: " + (", ".join(s.title for s in structure.back_matter) or "none found"),
             f"Figures/tables: {len(structure.captions)} captions"]
    uncertain = [h for h in structure.headings if h.uncertain]
    lines.append("Uncertain items:")
    lines.extend(f"- {h.text}: {', '.join(h.reasons) or 'weak heading signals'} (confidence {h.confidence:.2f})" for h in uncertain)
    if not uncertain:
        lines.append("- none")
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Detect headings in a .docx project write-up")
    parser.add_argument("document", type=Path)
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
    print(f"JSON written to: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
