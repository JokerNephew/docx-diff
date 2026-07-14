from __future__ import annotations

import csv
import hashlib
import io
import shutil
import subprocess
from collections import defaultdict
from pathlib import Path
from statistics import fmean
from typing import Any

import fitz

from .models import DocumentBlock, ParsedDocument, RenderedDocument
from .text_utils import compact_text, extract_label, normalize_text


class OcrError(RuntimeError):
    pass


def _intersection_ratio(left: fitz.Rect, right: fitz.Rect) -> float:
    intersection = left & right
    if intersection.is_empty:
        return 0.0
    denominator = min(max(left.get_area(), 1.0), max(right.get_area(), 1.0))
    return intersection.get_area() / denominator


def _covered_by_pdf_text(rect: fitz.Rect, pdf_words: list[fitz.Rect]) -> bool:
    center = fitz.Point((rect.x0 + rect.x1) / 2, (rect.y0 + rect.y1) / 2)
    for word in pdf_words:
        if _intersection_ratio(rect, word) >= 0.35 or word.contains(center):
            return True
    return False


def _available_languages(executable: str) -> set[str]:
    completed = subprocess.run(
        [executable, "--list-langs"],
        check=False,
        capture_output=True,
        text=True,
        timeout=30,
    )
    if completed.returncode != 0:
        return set()
    return {
        line.strip()
        for line in completed.stdout.splitlines()
        if line.strip() and not line.lower().startswith("list of available languages")
    }


def _run_tesseract(image_path: Path, executable: str, languages: str, timeout_seconds: int) -> list[dict[str, str]]:
    command = [
        executable,
        str(image_path),
        "stdout",
        "-l",
        languages,
        "--psm",
        "3",
        "tsv",
    ]
    try:
        completed = subprocess.run(
            command,
            check=False,
            capture_output=True,
            text=True,
            timeout=timeout_seconds,
        )
    except subprocess.TimeoutExpired as exc:
        raise OcrError(f"Tesseract timed out for {image_path}") from exc
    if completed.returncode != 0:
        raise OcrError((completed.stderr or "Tesseract failed").strip())
    return list(csv.DictReader(io.StringIO(completed.stdout), delimiter="\t"))


def augment_document_with_ocr(
    parsed: ParsedDocument,
    rendered: RenderedDocument,
    *,
    languages: str = "eng",
    min_confidence: float = 45.0,
    timeout_seconds_per_page: int = 120,
) -> list[str]:
    """Append OCR-only line blocks that are not already covered by the PDF text layer."""
    executable = shutil.which("tesseract")
    if not executable:
        raise OcrError("OCR was enabled but tesseract was not found")
    requested = {value for value in languages.split("+") if value}
    available = _available_languages(executable)
    missing = requested - available
    if missing:
        raise OcrError(f"Missing Tesseract language data: {', '.join(sorted(missing))}")
    if any(page.image_path is None for page in rendered.pages):
        raise OcrError("OCR requires render_pages=True")

    pdf = fitz.open(rendered.pdf_path)
    added = 0
    try:
        for page_meta, page in zip(rendered.pages, pdf):
            scale_x = page_meta.width / page.rect.width
            scale_y = page_meta.height / page.rect.height
            pdf_words = [fitz.Rect(word[:4]) for word in page.get_text("words")]
            rows = _run_tesseract(
                page_meta.image_path,  # type: ignore[arg-type]
                executable,
                languages,
                timeout_seconds_per_page,
            )
            groups: dict[tuple[int, int, int, int], list[dict[str, Any]]] = defaultdict(list)
            for row in rows:
                text = normalize_text(row.get("text", ""))
                if not text:
                    continue
                try:
                    confidence = float(row.get("conf", "-1"))
                    if confidence < min_confidence:
                        continue
                    x = float(row["left"])
                    y = float(row["top"])
                    width = float(row["width"])
                    height = float(row["height"])
                    rect_pt = fitz.Rect(
                        x / scale_x,
                        y / scale_y,
                        (x + width) / scale_x,
                        (y + height) / scale_y,
                    )
                    if _covered_by_pdf_text(rect_pt, pdf_words):
                        continue
                    key = (
                        page_meta.page_index,
                        int(row.get("block_num", "0")),
                        int(row.get("par_num", "0")),
                        int(row.get("line_num", "0")),
                    )
                    groups[key].append(
                        {
                            "text": text,
                            "confidence": confidence,
                            "word": int(row.get("word_num", "0")),
                            "rect": rect_pt,
                        }
                    )
                except (KeyError, TypeError, ValueError):
                    continue

            ordered_groups = sorted(
                groups.items(),
                key=lambda item: (
                    item[0][0],
                    min(value["rect"].y0 for value in item[1]),
                    min(value["rect"].x0 for value in item[1]),
                ),
            )
            for group_key, values in ordered_groups:
                values.sort(key=lambda value: (value["word"], value["rect"].x0))
                text = " ".join(value["text"] for value in values)
                if not compact_text(text):
                    continue
                rect = fitz.Rect(values[0]["rect"])
                for value in values[1:]:
                    rect.include_rect(value["rect"])
                confidence = fmean(value["confidence"] for value in values) / 100.0
                path = (
                    f"ocr/page[{page_meta.page_index + 1}]/block[{group_key[1]}]/"
                    f"paragraph[{group_key[2]}]/line[{group_key[3]}]"
                )
                block_id = "ocr-" + hashlib.sha1(
                    f"{path}|{text}".encode("utf-8")
                ).hexdigest()[:16]
                parsed.blocks.append(
                    DocumentBlock(
                        block_id=block_id,
                        path=path,
                        part="ocr",
                        kind="ocr",
                        text=text,
                        normalized=normalize_text(text),
                        compact=compact_text(text),
                        order=len(parsed.blocks),
                        label=extract_label(text),
                        metadata={
                            "ocrRectsPt": [
                                {
                                    "pageIndex": page_meta.page_index,
                                    "bbox": [rect.x0, rect.y0, rect.x1, rect.y1],
                                }
                            ],
                            "ocrConfidence": max(0.0, min(confidence, 1.0)),
                            "ocrLanguages": languages,
                        },
                    )
                )
                added += 1
    finally:
        pdf.close()

    parsed.warnings = [
        warning
        for warning in parsed.warnings
        if not warning.startswith("Image pixels and text inside images are ignored")
    ]
    return [f"OCR added {added} image-only text line blocks using {languages}."]
