from __future__ import annotations

import hashlib
import json
import re
import uuid
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from .coordinates import PdfCoordinateIndex
from .docx_parser import DocxParser
from .matcher import build_diff_spans, match_blocks
from .models import Alignment, CoordinateResult, DocumentBlock, RenderedDocument
from .ocr import augment_document_with_ocr
from .render import render_docx
from .text_utils import joined_block_text


@dataclass(frozen=True, slots=True)
class CompareOptions:
    output_dir: str | Path | None = None
    renderer: str = "auto"
    render_dpi: int = 160
    render_pages: bool = True
    include_same: bool = False
    use_llm: bool = True
    coordinate_padding_px: int = 3
    ocr_enabled: bool = False
    ocr_languages: str = "eng"
    ocr_min_confidence: float = 45.0
    write_json: bool = True


def _file_digest(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _safe_stem(value: str) -> str:
    value = re.sub(r"[^\w\-.\u3400-\u9fff]+", "-", value, flags=re.UNICODE).strip("-.")
    return value[:60] or "document"


def _rendered_document_json(rendered: RenderedDocument) -> dict[str, Any]:
    return {
        "name": rendered.source_path.name,
        "sourcePath": str(rendered.source_path),
        "pdfPath": str(rendered.pdf_path),
        "renderer": rendered.renderer,
        "pageCount": len(rendered.pages),
        "pages": [
            {
                "pageIndex": page.page_index,
                "width": page.width,
                "height": page.height,
                "pdfWidthPt": round(page.pdf_width_pt, 3),
                "pdfHeightPt": round(page.pdf_height_pt, 3),
                "imagePath": str(page.image_path) if page.image_path else None,
            }
            for page in rendered.pages
        ],
    }


class WordDiffEngine:
    def __init__(self, *, reviewer: Any = None, parser: DocxParser | None = None) -> None:
        self.reviewer = reviewer
        self.parser = parser or DocxParser()

    def compare(
        self,
        left_path: str | Path,
        right_path: str | Path,
        *,
        options: CompareOptions | None = None,
    ) -> dict[str, Any]:
        options = options or CompareOptions()
        left = self.parser.parse(left_path)
        right = self.parser.parse(right_path)
        left_hash = _file_digest(left.source_path)
        right_hash = _file_digest(right.source_path)
        pair_hash = hashlib.sha256(f"{left_hash}:{right_hash}".encode("ascii")).hexdigest()

        if options.output_dir is None:
            folder_name = (
                f"{_safe_stem(left.source_path.stem)}_vs_"
                f"{_safe_stem(right.source_path.stem)}-{pair_hash[:10]}"
            )
            output_dir = Path.cwd() / "word_diff_output" / folder_name
        else:
            output_dir = Path(options.output_dir).expanduser().resolve()
        output_dir.mkdir(parents=True, exist_ok=True)

        left_rendered = render_docx(
            left.source_path,
            output_dir / "left",
            renderer=options.renderer,
            dpi=options.render_dpi,
            render_images=options.render_pages,
        )
        right_rendered = render_docx(
            right.source_path,
            output_dir / "right",
            renderer=options.renderer,
            dpi=options.render_dpi,
            render_images=options.render_pages,
        )

        warnings = list(left.warnings) + list(right.warnings)
        if options.ocr_enabled:
            warnings.extend(
                augment_document_with_ocr(
                    left,
                    left_rendered,
                    languages=options.ocr_languages,
                    min_confidence=options.ocr_min_confidence,
                )
            )
            warnings.extend(
                augment_document_with_ocr(
                    right,
                    right_rendered,
                    languages=options.ocr_languages,
                    min_confidence=options.ocr_min_confidence,
                )
            )
            warnings = [
                warning
                for warning in warnings
                if not warning.startswith("Image pixels and text inside images are ignored")
            ]

        reviewer = self.reviewer if options.use_llm else None
        alignments = match_blocks(left.blocks, right.blocks, reviewer=reviewer)

        diffs: list[dict[str, Any]] = []
        with PdfCoordinateIndex(
            left_rendered,
            left.blocks,
            padding_px=options.coordinate_padding_px,
        ) as left_coordinates, PdfCoordinateIndex(
            right_rendered,
            right.blocks,
            padding_px=options.coordinate_padding_px,
        ) as right_coordinates:
            for alignment_position, alignment in enumerate(alignments):
                if alignment.relation == "same" and not options.include_same:
                    continue
                spans = build_diff_spans(alignment, left.blocks, right.blocks)
                for span_position, span in enumerate(spans):
                    if span.diff_type == "same" and not options.include_same:
                        continue
                    left_location = left_coordinates.locate_group_range(
                        alignment.left_indices,
                        span.left_start,
                        span.left_end,
                    )
                    right_location = right_coordinates.locate_group_range(
                        alignment.right_indices,
                        span.right_start,
                        span.right_end,
                    )
                    left_anchor = self._anchor_coordinate(
                        side="left",
                        alignment_position=alignment_position,
                        alignment=alignment,
                        alignments=alignments,
                        blocks=left.blocks,
                        coordinates=left_coordinates,
                    )
                    right_anchor = self._anchor_coordinate(
                        side="right",
                        alignment_position=alignment_position,
                        alignment=alignment,
                        alignments=alignments,
                        blocks=right.blocks,
                        coordinates=right_coordinates,
                    )
                    unique_key = self._unique_key(
                        pair_hash,
                        alignment,
                        span.diff_type,
                        span_position,
                        left.blocks,
                        right.blocks,
                    )
                    if span.left_text and not left_location.polygons:
                        warnings.append(f"Coordinate unresolved on left for diff {unique_key}")
                    if span.right_text and not right_location.polygons:
                        warnings.append(f"Coordinate unresolved on right for diff {unique_key}")
                    diffs.append(
                        self._diff_json(
                            unique_key=unique_key,
                            alignment=alignment,
                            span=span,
                            left_location=left_location,
                            right_location=right_location,
                            left_anchor=left_anchor,
                            right_anchor=right_anchor,
                            left_blocks=left.blocks,
                            right_blocks=right.blocks,
                        )
                    )

        summary = {"add": 0, "modify": 0, "delete": 0, "same": 0}
        for item in diffs:
            filter_type = item["filterType"]
            summary[filter_type] = summary.get(filter_type, 0) + 1

        result_path = output_dir / "result.json"
        result: dict[str, Any] = {
            "schemaVersion": "1.0",
            "comparisonId": pair_hash[:24],
            "resultPath": str(result_path),
            "docTitle": {
                "left": {"name": left.source_path.name},
                "right": {"name": right.source_path.name},
            },
            "coordinateSystem": {
                "unit": "px",
                "origin": "top-left",
                "pageIndexBase": 0,
                "polygonPointOrder": ["top-left", "top-right", "bottom-right", "bottom-left"],
                "renderDpi": options.render_dpi,
                "ocrEnabled": options.ocr_enabled,
            },
            "documents": {
                "left": _rendered_document_json(left_rendered),
                "right": _rendered_document_json(right_rendered),
            },
            "imgSrc": {
                "left": [str(page.image_path) for page in left_rendered.pages if page.image_path],
                "right": [str(page.image_path) for page in right_rendered.pages if page.image_path],
            },
            "summary": summary,
            "diffOptions": [
                {"label": "新增", "value": "add", "count": summary.get("add", 0)},
                {"label": "修改", "value": "modify", "count": summary.get("modify", 0)},
                {"label": "删除", "value": "delete", "count": summary.get("delete", 0)},
            ],
            "diffs": diffs,
            "statistics": {
                "leftBlockCount": len(left.blocks),
                "rightBlockCount": len(right.blocks),
                "alignmentCount": len(alignments),
                "llmReviewedAlignmentCount": sum(item.reviewed_by_llm for item in alignments),
                "leftOcrBlockCount": sum(block.kind == "ocr" for block in left.blocks),
                "rightOcrBlockCount": sum(block.kind == "ocr" for block in right.blocks),
            },
            "warnings": sorted(set(warnings)),
        }
        if options.write_json:
            result_path.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
        return result

    @staticmethod
    def _anchor_coordinate(
        *,
        side: str,
        alignment_position: int,
        alignment: Alignment,
        alignments: list[Alignment],
        blocks: list[DocumentBlock],
        coordinates: PdfCoordinateIndex,
    ) -> CoordinateResult:
        indices = alignment.left_indices if side == "left" else alignment.right_indices
        if not indices:
            for distance in range(1, len(alignments) + 1):
                candidates = (alignment_position - distance, alignment_position + distance)
                for candidate_position in candidates:
                    if not 0 <= candidate_position < len(alignments):
                        continue
                    candidate = alignments[candidate_position]
                    candidate_indices = candidate.left_indices if side == "left" else candidate.right_indices
                    if candidate_indices:
                        indices = (candidate_indices[-1],)
                        break
                if indices:
                    break
        if not indices:
            return CoordinateResult([], 0.0, "anchor_unresolved")
        first_index = indices[0]
        length = min(len(blocks[first_index].text), 80)
        return coordinates.locate_group_range((first_index,), 0, length)

    @staticmethod
    def _unique_key(
        pair_hash: str,
        alignment: Alignment,
        diff_type: str,
        span_position: int,
        left_blocks: list[DocumentBlock],
        right_blocks: list[DocumentBlock],
    ) -> str:
        left_paths = [left_blocks[index].path for index in alignment.left_indices]
        right_paths = [right_blocks[index].path for index in alignment.right_indices]
        source = json.dumps(
            {
                "pair": pair_hash,
                "left": left_paths,
                "right": right_paths,
                "type": diff_type,
                "span": span_position,
            },
            sort_keys=True,
            ensure_ascii=False,
        )
        return str(uuid.uuid5(uuid.NAMESPACE_URL, source))

    @staticmethod
    def _diff_json(
        *,
        unique_key: str,
        alignment: Alignment,
        span: Any,
        left_location: CoordinateResult,
        right_location: CoordinateResult,
        left_anchor: CoordinateResult,
        right_anchor: CoordinateResult,
        left_blocks: list[DocumentBlock],
        right_blocks: list[DocumentBlock],
    ) -> dict[str, Any]:
        filter_type = "modify" if span.diff_type == "modify_paragraph" else span.diff_type
        present_confidences = []
        if span.left_text:
            present_confidences.append(left_location.confidence)
        if span.right_text:
            present_confidences.append(right_location.confidence)
        coordinate_confidence = min(present_confidences) if present_confidences else 1.0
        return {
            "leftOrd": left_location.polygons,
            "rightOrd": right_location.polygons,
            "leftAnchorOrd": left_anchor.polygons[:1],
            "rightAnchorOrd": right_anchor.polygons[:1],
            "transcription": {"left": span.left_text, "right": span.right_text},
            "type": span.diff_type,
            "filterType": filter_type,
            "uniqueKey": unique_key,
            "leftDialogOpen": bool(span.left_text),
            "rightDialogOpen": bool(span.right_text),
            "matchConfidence": round(alignment.confidence, 4),
            "coordinateConfidence": round(coordinate_confidence, 4),
            "coordinateConfidenceBySide": {
                "left": round(left_location.confidence, 4),
                "right": round(right_location.confidence, 4),
            },
            "coordinateMethod": {
                "left": left_location.method,
                "right": right_location.method,
            },
            "source": {
                "leftBlockIds": [left_blocks[index].block_id for index in alignment.left_indices],
                "rightBlockIds": [right_blocks[index].block_id for index in alignment.right_indices],
                "leftPaths": [left_blocks[index].path for index in alignment.left_indices],
                "rightPaths": [right_blocks[index].path for index in alignment.right_indices],
                "alignmentReason": alignment.reason,
                "reviewedByLlm": alignment.reviewed_by_llm,
            },
        }


def compare_word_documents(
    left_path: str,
    right_path: str,
    *,
    output_dir: str | None = None,
    renderer: str = "auto",
    render_dpi: int = 160,
    render_pages: bool = True,
    include_same: bool = False,
    ocr_enabled: bool = False,
    ocr_languages: str = "eng",
) -> dict[str, Any]:
    """Standalone deterministic entry point; use WordDiffEngine for LLM review."""
    options = CompareOptions(
        output_dir=output_dir,
        renderer=renderer,
        render_dpi=render_dpi,
        render_pages=render_pages,
        include_same=include_same,
        ocr_enabled=ocr_enabled,
        ocr_languages=ocr_languages,
        use_llm=False,
    )
    return WordDiffEngine().compare(left_path, right_path, options=options)
