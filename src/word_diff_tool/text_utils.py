from __future__ import annotations

import re
import unicodedata
from collections.abc import Iterable


_WHITESPACE_RE = re.compile(r"\s+")
_LABEL_RE = re.compile(r"^\s*([^:：]{1,40})\s*[:：]")
_TOKEN_RE = re.compile(
    r"\d+(?:[.,:/-]\d+)*|[A-Za-z]+(?:['’_-][A-Za-z0-9]+)*|"
    r"[\u3400-\u4dbf\u4e00-\u9fff]|[^\s]",
    re.UNICODE,
)


def normalize_text(text: str) -> str:
    text = unicodedata.normalize("NFKC", text)
    text = text.replace("\u00a0", " ").replace("\u3000", " ")
    text = text.replace("\u200b", "").replace("\ufeff", "")
    return _WHITESPACE_RE.sub(" ", text).strip()


def compact_text(text: str) -> str:
    return "".join(ch for ch in normalize_text(text) if not ch.isspace())


def extract_label(text: str) -> str:
    match = _LABEL_RE.match(normalize_text(text))
    return normalize_text(match.group(1)) if match else ""


def joined_block_text(texts: Iterable[str]) -> str:
    return "\n".join(text for text in texts if text != "")


def compact_offset(text: str, original_offset: int) -> int:
    """Map an original string offset to its whitespace-free NFKC offset."""
    return len(compact_text(text[:original_offset]))


def tokenize_with_offsets(text: str) -> list[tuple[str, int, int]]:
    return [(m.group(0), m.start(), m.end()) for m in _TOKEN_RE.finditer(text)]


def is_short_field_value(text: str) -> bool:
    normalized = normalize_text(text)
    if not normalized or len(normalized) > 80:
        return False
    if "\n" in text:
        return False
    if extract_label(normalized):
        return len(normalized) <= 48
    word_count = len(normalized.split())
    punctuation = sum(ch in "。！？!?;；" for ch in normalized)
    return word_count <= 5 and punctuation == 0
