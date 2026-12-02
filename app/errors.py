"""Shared processing errors and safe stage names."""
from __future__ import annotations


PROCESSING_STAGES = frozenset(
    {"read", "detect", "format", "front_matter", "sections", "pdf"}
)


def safe_stage(stage: str) -> str:
    return stage if isinstance(stage, str) and stage in PROCESSING_STAGES else "format"


class FormatError(ValueError):
    """A processing failure associated with a safe pipeline stage."""

    def __init__(self, message: str, *, stage: str = "format"):
        super().__init__(message)
        self.stage = safe_stage(stage)
