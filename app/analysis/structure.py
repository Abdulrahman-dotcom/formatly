"""JSON-friendly structure records used by the analysis phase."""
from __future__ import annotations

from dataclasses import asdict, dataclass, field
from typing import Any


@dataclass
class Block:
    kind: str
    text: str
    position: int
    facts: dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class Heading:
    text: str
    level: int
    position: int
    confidence: float
    reasons: list[str] = field(default_factory=list)
    uncertain: bool = False
    positions: list[int] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class Section:
    title: str
    kind: str
    position: int
    confidence: float = 1.0
    uncertain: bool = False

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class DocumentStructure:
    title: str | None = None
    headings: list[Heading] = field(default_factory=list)
    blocks: list[Block] = field(default_factory=list)
    front_matter: list[Section] = field(default_factory=list)
    back_matter: list[Section] = field(default_factory=list)
    captions: list[Block] = field(default_factory=list)
    chapters: list[Heading] = field(default_factory=list)
    needs_review: list[Heading] = field(default_factory=list)
    cover_lines: int = 0
    cover_page_lines: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {"title": self.title, "headings": [x.to_dict() for x in self.headings],
                "blocks": [x.to_dict() for x in self.blocks],
                "front_matter": [x.to_dict() for x in self.front_matter],
                "back_matter": [x.to_dict() for x in self.back_matter],
                "captions": [x.to_dict() for x in self.captions],
                "chapters": [x.to_dict() for x in self.chapters],
                "needs_review": [x.to_dict() for x in self.needs_review],
                "cover_lines": self.cover_lines,
                "cover_page_lines": list(self.cover_page_lines)}
