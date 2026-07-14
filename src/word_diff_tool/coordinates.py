from __future__ import annotations

import unicodedata
from bisect import bisect_right
from dataclasses import dataclass
from pathlib import Path

import fitz

from .models import CoordinateResult, DocumentBlock, RenderedDocument
from .text_utils import compact_offset, compact_text, joined_block_text


@dataclass(frozen=True, slots=True)
class _CharRef:
    page_index: int
    rect: fitz.Rect


@dataclass(frozen=True, slots=True)
class _LocatedRects:
    rects: list[tuple[int, fitz.Rect]]
    confidence: float
    method: str


@dataclass(frozen=True, slots=True)
class _ChunkState:
    """One non-overlapping, document-order chain of located target chunks."""

    end: int
    covered: int
    start: int | None
    previous: _ChunkState | None = None
    position: int | None = None
    length: int = 0


def _is_header_or_footer(block: DocumentBlock) -> bool:
    """Table paragraphs keep ``table_cell`` kind, so their part is authoritative."""

    part = block.part.rsplit("/", 1)[-1].removesuffix(".xml")
    return block.kind in {"header", "footer"} or any(
        part == prefix or (part.startswith(prefix) and part[len(prefix) :].isdigit())
        for prefix in ("header", "footer")
    )


class PdfCoordinateIndex:
    """Map logical DOCX block character ranges to rendered PDF coordinates."""

    def __init__(
        self,
        rendered: RenderedDocument,
        blocks: list[DocumentBlock],
        *,
        padding_px: int = 3,
    ) -> None:
        self.rendered = rendered
        self.blocks = blocks
        self.padding_px = max(0, padding_px)
        self.pdf = fitz.open(rendered.pdf_path)
        self.stream, self.refs = self._build_character_stream()
        self._block_cache: dict[str, tuple[int, int] | None] = {}
        self._max_order = max((block.order for block in blocks), default=1)

    def close(self) -> None:
        self.pdf.close()

    def __enter__(self) -> "PdfCoordinateIndex":
        return self

    def __exit__(self, *_: object) -> None:
        self.close()

    def _build_character_stream(self) -> tuple[str, list[_CharRef]]:
        characters: list[str] = []
        refs: list[_CharRef] = []
        for page_index, page in enumerate(self.pdf):
            raw = page.get_text("rawdict")
            for block in raw.get("blocks", []):
                if block.get("type", 0) != 0:
                    continue
                for line in block.get("lines", []):
                    for span in line.get("spans", []):
                        for char in span.get("chars", []):
                            value = unicodedata.normalize("NFKC", char.get("c", ""))
                            if not value:
                                continue
                            rect = fitz.Rect(char["bbox"])
                            for expanded in value:
                                if expanded.isspace():
                                    continue
                                characters.append(expanded)
                                refs.append(_CharRef(page_index, rect))
        return "".join(characters), refs

    @staticmethod
    def _find_all(haystack: str, needle: str, *, limit: int = 500) -> list[int]:
        if not needle:
            return []
        positions: list[int] = []
        start = 0
        while len(positions) < limit:
            position = haystack.find(needle, start)
            if position < 0:
                break
            positions.append(position)
            start = position + 1
        return positions

    def _expected_stream_position(self, block: DocumentBlock) -> float:
        if not self.stream:
            return 0.0
        return (block.order / max(self._max_order, 1)) * max(len(self.stream) - 1, 0)

    def _block_occurrence(self, block: DocumentBlock) -> tuple[int, int] | None:
        if block.block_id in self._block_cache:
            return self._block_cache[block.block_id]
        query = block.compact
        positions = self._find_all(self.stream, query)
        if not positions:
            self._block_cache[block.block_id] = None
            return None
        expected = self._expected_stream_position(block)
        position = min(positions, key=lambda value: abs(value - expected))
        value = (position, position + len(query))
        self._block_cache[block.block_id] = value
        return value

    def locate_group_range(
        self,
        indices: tuple[int, ...],
        start: int,
        end: int,
    ) -> CoordinateResult:
        if not indices or end <= start:
            return CoordinateResult([], 1.0, "empty")
        texts = [self.blocks[index].text for index in indices]
        combined = joined_block_text(texts)
        start = max(0, min(start, len(combined)))
        end = max(start, min(end, len(combined)))
        if end <= start:
            return CoordinateResult([], 1.0, "empty")

        located_parts: list[_LocatedRects] = []
        cursor = 0
        for block_index, text in zip(indices, texts):
            block_start = cursor
            block_end = cursor + len(text)
            overlap_start = max(start, block_start)
            overlap_end = min(end, block_end)
            if overlap_end > overlap_start:
                located_parts.append(
                    self._locate_block_slice(
                        self.blocks[block_index],
                        overlap_start - block_start,
                        overlap_end - block_start,
                    )
                )
            cursor = block_end + 1

        rects: list[tuple[int, fitz.Rect]] = []
        methods: list[str] = []
        confidences: list[float] = []
        for part in located_parts:
            rects.extend(part.rects)
            methods.append(part.method)
            confidences.append(part.confidence)
        if not rects:
            return CoordinateResult([], 0.0, "unresolved")
        merged = self._merge_rects(rects)
        polygons = [self._to_polygon(page_index, rect) for page_index, rect in merged]
        confidence = min(confidences) if confidences else 0.0
        method = "+".join(sorted(set(methods))) if methods else "unresolved"
        return CoordinateResult(polygons, confidence, method)

    def _locate_block_slice(self, block: DocumentBlock, start: int, end: int) -> _LocatedRects:
        if block.kind == "ocr" and block.metadata.get("ocrRectsPt"):
            rects = [
                (int(value["pageIndex"]), fitz.Rect(value["bbox"]))
                for value in block.metadata["ocrRectsPt"]
            ]
            return _LocatedRects(
                rects,
                float(block.metadata.get("ocrConfidence", 0.6)),
                "ocr_page_image",
            )
        target = block.text[start:end]
        target_compact = compact_text(target)
        if not target_compact:
            return _LocatedRects([], 1.0, "empty")
        prefix_offset = compact_offset(block.text, start)
        target_length = len(target_compact)

        # A header/footer is represented once in OOXML but rendered once per
        # applicable page.  Locate every rendered occurrence of the complete
        # logical block, then project the changed slice into each occurrence.
        # Doing this before the ordinary block cache prevents the first page
        # from incorrectly winning as the sole coordinate match.
        if _is_header_or_footer(block):
            block_positions = self._find_all(self.stream, block.compact)
            repeated_refs: list[_CharRef] = []
            for position in block_positions:
                stream_start = position + prefix_offset
                stream_end = stream_start + target_length
                if self.stream[stream_start:stream_end] == target_compact:
                    repeated_refs.extend(self.refs[stream_start:stream_end])
            if repeated_refs:
                return _LocatedRects(
                    self._refs_to_rects(repeated_refs),
                    0.96,
                    "repeated_header_footer",
                )

        block_occurrence = self._block_occurrence(block)
        if block_occurrence is not None:
            stream_start = block_occurrence[0] + prefix_offset
            stream_end = stream_start + target_length
            if self.stream[stream_start:stream_end] == target_compact:
                return _LocatedRects(
                    self._refs_to_rects(self.refs[stream_start:stream_end]),
                    1.0,
                    "block_character_map",
                )

        occurrences = self._find_all(self.stream, target_compact)
        if occurrences:
            if _is_header_or_footer(block):
                all_refs: list[_CharRef] = []
                for occurrence in occurrences:
                    all_refs.extend(self.refs[occurrence : occurrence + target_length])
                return _LocatedRects(self._refs_to_rects(all_refs), 0.94, "repeated_header_footer")
            expected = self._expected_stream_position(block)
            occurrence = min(occurrences, key=lambda value: abs(value - expected))
            confidence = 0.94 if len(occurrences) == 1 else 0.82
            return _LocatedRects(
                self._refs_to_rects(self.refs[occurrence : occurrence + target_length]),
                confidence,
                "global_character_map" if len(occurrences) == 1 else "ambiguous_character_map",
            )

        chunked = self._locate_by_chunks(block, target_compact)
        if chunked.rects:
            return chunked
        searched = self._locate_with_pdf_search(block, target)
        if searched.rects:
            return searched
        return _LocatedRects([], 0.0, "unresolved")

    def _locate_by_chunks(self, block: DocumentBlock, target: str) -> _LocatedRects:
        if len(target) < 12:
            return _LocatedRects([], 0.0, "chunk_unavailable")
        chunk_size = 24
        chunks = [target[index : index + chunk_size] for index in range(0, len(target), chunk_size)]
        expected = self._expected_stream_position(block)

        # Keep only non-dominated chains: an earlier chain with an equal or
        # better score can satisfy every future match that a later one can.
        states = [_ChunkState(0, 0, None)]
        for chunk in chunks:
            if len(chunk) < 4:
                continue
            positions = self._find_all(self.stream, chunk, limit=max(500, len(self.stream)))
            if not positions:
                continue

            ends = [state.end for state in states]
            candidates = list(states)  # Skipping this target chunk is allowed.
            for position in positions:
                previous_index = bisect_right(ends, position) - 1
                if previous_index < 0:
                    continue
                previous = states[previous_index]
                candidates.append(
                    _ChunkState(
                        end=position + len(chunk),
                        covered=previous.covered + len(chunk),
                        start=position if previous.start is None else previous.start,
                        previous=previous,
                        position=position,
                        length=len(chunk),
                    )
                )

            best_by_end: dict[int, _ChunkState] = {}
            for candidate in candidates:
                current = best_by_end.get(candidate.end)
                if current is None or self._chunk_state_score(candidate, expected) > self._chunk_state_score(
                    current, expected
                ):
                    best_by_end[candidate.end] = candidate

            states = []
            best_score = (-1, float("-inf"))
            for end in sorted(best_by_end):
                candidate = best_by_end[end]
                score = self._chunk_state_score(candidate, expected)
                if score > best_score:
                    states.append(candidate)
                    best_score = score

        best = max(states, key=lambda state: self._chunk_state_score(state, expected))
        coverage = best.covered / len(target)
        if coverage < 0.5:
            return _LocatedRects([], 0.0, "chunk_insufficient")

        matches: list[tuple[int, int]] = []
        state = best
        while state.position is not None:
            matches.append((state.position, state.length))
            assert state.previous is not None
            state = state.previous
        matches.reverse()
        collected = [ref for position, length in matches for ref in self.refs[position : position + length]]

        # Interpolate from modest confidence at 50% coverage to the existing
        # 0.87 ceiling; truncated rendering must not look nearly complete.
        confidence = 0.37 + 0.5 * coverage
        return _LocatedRects(self._refs_to_rects(collected), confidence, "chunk_character_map")

    @staticmethod
    def _chunk_state_score(state: _ChunkState, expected: float) -> tuple[int, float]:
        distance = abs(state.start - expected) if state.start is not None else float("inf")
        return state.covered, -distance

    def _locate_with_pdf_search(self, block: DocumentBlock, target: str) -> _LocatedRects:
        target = target.strip()
        if not target:
            return _LocatedRects([], 0.0, "pdf_search_empty")
        hits: list[tuple[int, fitz.Rect]] = []
        for page_index, page in enumerate(self.pdf):
            try:
                for rect in page.search_for(target):
                    hits.append((page_index, fitz.Rect(rect)))
            except Exception:
                continue
        if not hits:
            return _LocatedRects([], 0.0, "pdf_search_miss")
        expected_page = (block.order / max(self._max_order, 1)) * max(len(self.pdf) - 1, 0)
        if not _is_header_or_footer(block) and len(hits) > 1:
            chosen = min(hits, key=lambda item: abs(item[0] - expected_page))
            hits = [chosen]
        return _LocatedRects(hits, 0.72 if len(hits) == 1 else 0.65, "pdf_search")

    @staticmethod
    def _refs_to_rects(refs: list[_CharRef]) -> list[tuple[int, fitz.Rect]]:
        if not refs:
            return []
        result: list[tuple[int, fitz.Rect]] = []
        current_page = refs[0].page_index
        current = fitz.Rect(refs[0].rect)
        for ref in refs[1:]:
            rect = ref.rect
            current_height = max(current.height, rect.height, 1.0)
            same_line = (
                ref.page_index == current_page
                and abs(rect.y0 - current.y0) <= current_height * 0.7
                and rect.x0 - current.x1 <= current_height * 2.5
                and rect.x1 >= current.x0 - current_height
            )
            if same_line:
                current.include_rect(rect)
            else:
                result.append((current_page, current))
                current_page = ref.page_index
                current = fitz.Rect(rect)
        result.append((current_page, current))
        return result

    @staticmethod
    def _merge_rects(rects: list[tuple[int, fitz.Rect]]) -> list[tuple[int, fitz.Rect]]:
        if not rects:
            return []
        ordered = sorted(rects, key=lambda item: (item[0], item[1].y0, item[1].x0))
        merged: list[tuple[int, fitz.Rect]] = []
        for page_index, rect in ordered:
            if not merged:
                merged.append((page_index, fitz.Rect(rect)))
                continue
            last_page, last_rect = merged[-1]
            height = max(last_rect.height, rect.height, 1.0)
            if (
                page_index == last_page
                and abs(rect.y0 - last_rect.y0) <= height * 0.6
                and rect.x0 - last_rect.x1 <= height * 1.8
            ):
                last_rect.include_rect(rect)
            else:
                merged.append((page_index, fitz.Rect(rect)))
        return merged

    def _to_polygon(self, page_index: int, rect: fitz.Rect) -> list[list[int]]:
        page = self.rendered.pages[page_index]
        scale_x = page.width / page.pdf_width_pt
        scale_y = page.height / page.pdf_height_pt
        x0 = max(0, round(rect.x0 * scale_x) - self.padding_px)
        y0 = max(0, round(rect.y0 * scale_y) - self.padding_px)
        x1 = min(page.width, round(rect.x1 * scale_x) + self.padding_px)
        y1 = min(page.height, round(rect.y1 * scale_y) + self.padding_px)
        return [
            [page_index, x0, y0],
            [page_index, x1, y0],
            [page_index, x1, y1],
            [page_index, x0, y1],
        ]
