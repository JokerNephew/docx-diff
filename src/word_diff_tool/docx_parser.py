from __future__ import annotations

import hashlib
import zipfile
from collections.abc import Iterator
from pathlib import Path
from typing import Any

from lxml import etree

from .models import DocumentBlock, ParsedDocument
from .text_utils import compact_text, extract_label, normalize_text


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W_NS}

# These revision containers are not part of Word's current visible document.
_HIDDEN_CONTAINERS = frozenset({"del", "moveFrom"})
_TRANSPARENT_CONTAINERS = frozenset(
    {"sdt", "sdtContent", "customXml", "smartTag", "ins", "moveTo"}
)


class DocxParseError(ValueError):
    pass


def _local_name(element: etree._Element) -> str:
    return etree.QName(element).localname


def _is_inside(element: etree._Element, local_name: str, stop: etree._Element) -> bool:
    for ancestor in element.iterancestors():
        if ancestor is stop:
            return False
        if _local_name(ancestor) == local_name:
            return True
    return False


def _has_visible_content(node: etree._Element) -> bool:
    """Return whether a compatibility branch contains extractable visible text."""
    for child in node:
        name = _local_name(child)
        if name in _HIDDEN_CONTAINERS:
            continue
        if name == "AlternateContent":
            branch = _alternate_content_branch(child)
            if branch is not None and _has_visible_content(branch):
                return True
        elif name == "t" and child.text:
            return True
        elif name in {"tab", "br", "cr", "noBreakHyphen", "softHyphen", "sym"}:
            return True
        elif _has_visible_content(child):
            return True
    return False


def _alternate_content_branch(element: etree._Element) -> etree._Element | None:
    """Select one Word-visible branch, preferring the first non-empty Choice."""
    choices = [child for child in element if _local_name(child) == "Choice"]
    fallbacks = [child for child in element if _local_name(child) == "Fallback"]
    for choice in choices:
        if _has_visible_content(choice):
            return choice
    return fallbacks[0] if fallbacks else (choices[0] if choices else None)


def _visible_children(node: etree._Element) -> Iterator[etree._Element]:
    """Yield effective children after revision and compatibility filtering."""
    for child in node:
        name = _local_name(child)
        if name in _HIDDEN_CONTAINERS:
            continue
        if name == "AlternateContent":
            branch = _alternate_content_branch(child)
            if branch is not None:
                yield from _visible_children(branch)
        else:
            yield child


def _visible_descendants(node: etree._Element) -> Iterator[etree._Element]:
    for child in _visible_children(node):
        yield child
        yield from _visible_descendants(child)


def _symbol_text(element: etree._Element) -> str:
    """Decode w:sym deterministically without guessing font-specific glyph maps."""
    raw = element.get(f"{{{W_NS}}}char", "")
    if not raw:
        return ""
    try:
        codepoint = int(raw, 16)
        if 0 <= codepoint <= 0x10FFFF and not 0xD800 <= codepoint <= 0xDFFF:
            return chr(codepoint)
    except ValueError:
        pass
    font = element.get(f"{{{W_NS}}}font", "")
    return f"[SYM:{font}:{raw.upper()}]"


def _paragraph_text(paragraph: etree._Element, *, exclude_text_boxes: bool = True) -> str:
    pieces: list[str] = []
    for node in _visible_descendants(paragraph):
        name = _local_name(node)
        if exclude_text_boxes and _is_inside(node, "txbxContent", paragraph):
            continue
        if name == "t" and node.text:
            pieces.append(node.text)
        elif name == "tab":
            pieces.append("\t")
        elif name in {"br", "cr"}:
            pieces.append("\n")
        elif name == "noBreakHyphen":
            pieces.append("\u2011")
        elif name == "softHyphen":
            pieces.append("\u00ad")
        elif name == "sym":
            pieces.append(_symbol_text(node))
    return "".join(pieces)


def _style_name(paragraph: etree._Element) -> str:
    values = paragraph.xpath("./w:pPr/w:pStyle/@w:val", namespaces=NS)
    return values[0] if values else ""


def _block_id(part: str, path: str, text: str) -> str:
    digest = hashlib.sha1(f"{part}|{path}|{text}".encode("utf-8")).hexdigest()[:16]
    return f"b-{digest}"


class DocxParser:
    """Extract logical text blocks without depending on Word Run boundaries."""

    def parse(self, path: str | Path) -> ParsedDocument:
        source = Path(path).expanduser().resolve()
        if source.suffix.lower() != ".docx":
            raise DocxParseError(f"Only .docx is supported: {source}")
        if not source.is_file():
            raise FileNotFoundError(source)
        if not zipfile.is_zipfile(source):
            raise DocxParseError(f"Invalid or encrypted DOCX: {source}")

        blocks: list[DocumentBlock] = []
        warnings: list[str] = []
        with zipfile.ZipFile(source) as archive:
            names = set(archive.namelist())
            if "word/document.xml" not in names:
                raise DocxParseError(f"DOCX has no word/document.xml: {source}")

            self._parse_part(
                etree.fromstring(archive.read("word/document.xml")),
                part="document",
                default_kind="paragraph",
                blocks=blocks,
            )
            for prefix, kind in (("word/header", "header"), ("word/footer", "footer")):
                for name in sorted(n for n in names if n.startswith(prefix) and n.endswith(".xml")):
                    self._parse_part(
                        etree.fromstring(archive.read(name)),
                        part=name.removeprefix("word/").removesuffix(".xml"),
                        default_kind=kind,
                        blocks=blocks,
                    )
            for name, kind in (("word/footnotes.xml", "footnote"), ("word/endnotes.xml", "endnote")):
                if name in names:
                    self._parse_part(
                        etree.fromstring(archive.read(name)),
                        part=name.removeprefix("word/").removesuffix(".xml"),
                        default_kind=kind,
                        blocks=blocks,
                    )

            if any(n.startswith("word/embeddings/") for n in names):
                warnings.append("Embedded objects are not compared.")
            if any(n.startswith("word/media/") for n in names):
                warnings.append("Image pixels and text inside images are ignored unless OCR is enabled.")

        return ParsedDocument(source_path=source, blocks=blocks, warnings=warnings)

    def _parse_part(
        self,
        root: etree._Element,
        *,
        part: str,
        default_kind: str,
        blocks: list[DocumentBlock],
    ) -> None:
        order_state = {"value": len(blocks)}
        self._walk_container(
            root,
            path=part,
            part=part,
            default_kind=default_kind,
            blocks=blocks,
            order_state=order_state,
            table_context=None,
        )

    def _walk_container(
        self,
        node: etree._Element,
        *,
        path: str,
        part: str,
        default_kind: str,
        blocks: list[DocumentBlock],
        order_state: dict[str, int],
        table_context: dict[str, int] | None,
    ) -> None:
        counters: dict[str, int] = {}
        for child in _visible_children(node):
            name = _local_name(child)
            counters[name] = counters.get(name, 0) + 1
            child_path = f"{path}/{name}[{counters[name]}]"

            if name == "p":
                kind = "table_cell" if table_context is not None else default_kind
                self._append_paragraph(
                    child,
                    path=child_path,
                    part=part,
                    kind=kind,
                    blocks=blocks,
                    order_state=order_state,
                    metadata=table_context or {},
                )
                self._extract_text_boxes(
                    child,
                    path=child_path,
                    part=part,
                    blocks=blocks,
                    order_state=order_state,
                )
            elif name == "tbl":
                table_number = counters[name]
                self._walk_table(
                    child,
                    path=child_path,
                    part=part,
                    default_kind=default_kind,
                    blocks=blocks,
                    order_state=order_state,
                    table_number=table_number,
                )
            elif name in {
                "body",
                "hdr",
                "ftr",
                "footnote",
                "endnote",
                "tc",
                *_TRANSPARENT_CONTAINERS,
            }:
                self._walk_container(
                    child,
                    path=child_path,
                    part=part,
                    default_kind=default_kind,
                    blocks=blocks,
                    order_state=order_state,
                    table_context=table_context,
                )

    def _walk_table(
        self,
        table: etree._Element,
        *,
        path: str,
        part: str,
        default_kind: str,
        blocks: list[DocumentBlock],
        order_state: dict[str, int],
        table_number: int,
    ) -> None:
        rows = list(self._wrapped_structures(table, "tr"))
        for row_index, row in enumerate(rows):
            cells = list(self._wrapped_structures(row, "tc"))
            for cell_index, cell in enumerate(cells):
                context: dict[str, Any] = {
                    "table": table_number - 1,
                    "row": row_index,
                    "cell": cell_index,
                }
                self._walk_container(
                    cell,
                    path=f"{path}/tr[{row_index + 1}]/tc[{cell_index + 1}]",
                    part=part,
                    default_kind=default_kind,
                    blocks=blocks,
                    order_state=order_state,
                    table_context=context,
                )

    def _wrapped_structures(
        self,
        node: etree._Element,
        target: str,
    ) -> Iterator[etree._Element]:
        """Find logical rows/cells through visible wrappers, without crossing tables."""
        for child in _visible_children(node):
            name = _local_name(child)
            if name == target:
                yield child
            elif name in _TRANSPARENT_CONTAINERS:
                yield from self._wrapped_structures(child, target)

    def _append_paragraph(
        self,
        paragraph: etree._Element,
        *,
        path: str,
        part: str,
        kind: str,
        blocks: list[DocumentBlock],
        order_state: dict[str, int],
        metadata: dict[str, Any],
    ) -> None:
        text = _paragraph_text(paragraph, exclude_text_boxes=True)
        normalized = normalize_text(text)
        if not normalized:
            return
        block_metadata = dict(metadata)
        style = _style_name(paragraph)
        if style:
            block_metadata["style"] = style
        blocks.append(
            DocumentBlock(
                block_id=_block_id(part, path, text),
                path=path,
                part=part,
                kind=kind,  # type: ignore[arg-type]
                text=text,
                normalized=normalized,
                compact=compact_text(text),
                order=order_state["value"],
                label=extract_label(text),
                metadata=block_metadata,
            )
        )
        order_state["value"] += 1

    def _extract_text_boxes(
        self,
        paragraph: etree._Element,
        *,
        path: str,
        part: str,
        blocks: list[DocumentBlock],
        order_state: dict[str, int],
    ) -> None:
        text_boxes = [
            node
            for node in _visible_descendants(paragraph)
            if _local_name(node) == "txbxContent"
            and not _is_inside(node, "txbxContent", paragraph)
        ]
        for box_index, text_box in enumerate(text_boxes, start=1):
            paragraphs = [
                node for node in _visible_descendants(text_box) if _local_name(node) == "p"
            ]
            for paragraph_index, inner in enumerate(paragraphs, start=1):
                text = _paragraph_text(inner, exclude_text_boxes=True)
                normalized = normalize_text(text)
                if not normalized:
                    continue
                box_path = f"{path}/txbx[{box_index}]/p[{paragraph_index}]"
                blocks.append(
                    DocumentBlock(
                        block_id=_block_id(part, box_path, text),
                        path=box_path,
                        part=part,
                        kind="text_box",
                        text=text,
                        normalized=normalized,
                        compact=compact_text(text),
                        order=order_state["value"],
                        label=extract_label(text),
                        metadata={"textBox": box_index},
                    )
                )
                order_state["value"] += 1
