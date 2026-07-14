from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Literal


BlockKind = Literal[
    "paragraph",
    "table_cell",
    "header",
    "footer",
    "text_box",
    "footnote",
    "endnote",
    "ocr",
]


@dataclass(frozen=True, slots=True)
class DocumentBlock:
    block_id: str
    path: str
    part: str
    kind: BlockKind
    text: str
    normalized: str
    compact: str
    order: int
    label: str = ""
    metadata: dict[str, Any] = field(default_factory=dict)


@dataclass(slots=True)
class ParsedDocument:
    source_path: Path
    blocks: list[DocumentBlock]
    warnings: list[str] = field(default_factory=list)


Relation = Literal["same", "modify", "add", "delete"]


@dataclass(frozen=True, slots=True)
class Alignment:
    left_indices: tuple[int, ...]
    right_indices: tuple[int, ...]
    relation: Relation
    confidence: float
    reason: str
    segment_id: str = ""
    reviewed_by_llm: bool = False


DiffType = Literal[
    "same",
    "modify",
    "modify_paragraph",
    "add",
    "delete",
]


@dataclass(frozen=True, slots=True)
class DiffSpan:
    diff_type: DiffType
    left_text: str
    right_text: str
    left_start: int
    left_end: int
    right_start: int
    right_end: int


@dataclass(frozen=True, slots=True)
class RenderedPage:
    page_index: int
    width: int
    height: int
    pdf_width_pt: float
    pdf_height_pt: float
    image_path: Path | None


@dataclass(slots=True)
class RenderedDocument:
    source_path: Path
    pdf_path: Path
    pages: list[RenderedPage]
    renderer: str


@dataclass(frozen=True, slots=True)
class CoordinateResult:
    polygons: list[list[list[int]]]
    confidence: float
    method: str
