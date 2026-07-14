from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import random
import shutil
import zipfile
from dataclasses import asdict, dataclass, field, replace as dataclass_replace
from pathlib import Path
from typing import Callable, Iterable

from lxml import etree

from word_diff_tool.docx_parser import DocxParser
from word_diff_tool.matcher import build_diff_spans, match_blocks
from word_diff_tool.models import DocumentBlock, ParsedDocument
from word_diff_tool.text_utils import compact_text, extract_label, normalize_text


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
V_NS = "urn:schemas-microsoft-com:vml"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_NS = "http://www.w3.org/XML/1998/namespace"
NS = {"w": W_NS, "r": R_NS}
W = f"{{{W_NS}}}"

TEMPLATE_NAME = "申请书类文档-网银用户设置表 新增用户-历史样本.docx"
Mutator = Callable[["DocxPackage"], None]


@dataclass(frozen=True, slots=True)
class ExpectedEdit:
    """One user-visible edit; this is the unit used for recall."""

    name: str
    diff_type: str
    part: str
    kind: str
    left_text: str
    right_text: str
    left_path: str = ""
    right_path: str = ""


@dataclass(frozen=True, slots=True)
class Prediction:
    diff_type: str
    left_text: str
    right_text: str
    left_parts: tuple[str, ...]
    right_parts: tuple[str, ...]
    left_kinds: tuple[str, ...]
    right_kinds: tuple[str, ...]
    left_paths: tuple[str, ...]
    right_paths: tuple[str, ...]

    def describe(self) -> str:
        return (
            f"{self.diff_type}: {self.left_text!r} -> {self.right_text!r} "
            f"({self.left_paths or self.right_paths})"
        )


@dataclass(frozen=True, slots=True)
class CorpusCase:
    name: str
    left_mutators: tuple[Mutator, ...] = ()
    right_mutators: tuple[Mutator, ...] = ()
    expected: tuple[ExpectedEdit, ...] = ()


@dataclass(frozen=True, slots=True)
class GeneratedCase:
    definition: CorpusCase
    left_path: Path
    right_path: Path


@dataclass(slots=True)
class CaseScore:
    name: str
    tp: int
    fp: int
    fn: int
    predictions: list[Prediction] = field(default_factory=list)
    false_positives: list[Prediction] = field(default_factory=list)
    false_negatives: list[ExpectedEdit] = field(default_factory=list)
    coverage_misses: list[str] = field(default_factory=list)


@dataclass(slots=True)
class CorpusReport:
    template: str
    template_sha256_before: str
    template_sha256_after: str
    cases: list[CaseScore]
    sweep: SweepReport | None = None
    mixed_sweep: SweepReport | None = None

    @property
    def tp(self) -> int:
        return sum(case.tp for case in self.cases)

    @property
    def fp(self) -> int:
        return sum(case.fp for case in self.cases)

    @property
    def fn(self) -> int:
        return sum(case.fn for case in self.cases)

    @property
    def precision(self) -> float:
        denominator = self.tp + self.fp
        return self.tp / denominator if denominator else 1.0

    @property
    def recall(self) -> float:
        denominator = self.tp + self.fn
        return self.tp / denominator if denominator else 1.0

    @property
    def coverage_misses(self) -> list[str]:
        return [miss for case in self.cases for miss in case.coverage_misses]

    @property
    def passed(self) -> bool:
        return (
            self.template_sha256_before == self.template_sha256_after
            and self.precision == 1.0
            and self.recall == 1.0
            and not self.coverage_misses
            and (self.sweep is None or self.sweep.passed)
            and (self.mixed_sweep is None or self.mixed_sweep.passed)
        )

    def summary(self) -> str:
        core = (
            f"TP={self.tp} FP={self.fp} FN={self.fn} "
            f"Precision={self.precision:.4f} Recall={self.recall:.4f}"
        )
        extras = []
        if self.sweep is not None:
            extras.append(f"Sweep[{self.sweep.summary()}]")
        if self.mixed_sweep is not None:
            extras.append(f"Mixed[{self.mixed_sweep.summary()}]")
        return " ".join((core, *extras))

    def diagnostics(self) -> str:
        lines = [self.summary()]
        for case in self.cases:
            if not (case.fp or case.fn or case.coverage_misses):
                continue
            lines.append(f"[{case.name}] TP={case.tp} FP={case.fp} FN={case.fn}")
            lines.extend(f"  FP {item.describe()}" for item in case.false_positives)
            lines.extend(
                f"  FN {item.diff_type}: {item.left_text!r} -> {item.right_text!r}"
                for item in case.false_negatives
            )
            lines.extend(f"  COVERAGE {item}" for item in case.coverage_misses)
        if self.template_sha256_before != self.template_sha256_after:
            lines.append("The original template hash changed while the corpus ran.")
        for sweep in (self.sweep, self.mixed_sweep):
            if sweep is not None and not sweep.passed:
                lines.append(sweep.diagnostics())
        return "\n".join(lines)

    def to_dict(self) -> dict[str, object]:
        return {
            "template": self.template,
            "templateSha256Before": self.template_sha256_before,
            "templateSha256After": self.template_sha256_after,
            "caseCount": len(self.cases),
            "tp": self.tp,
            "fp": self.fp,
            "fn": self.fn,
            "precision": self.precision,
            "recall": self.recall,
            "coverageMisses": self.coverage_misses,
            "passed": self.passed,
            "sweep": self.sweep.to_dict() if self.sweep is not None else None,
            "mixedSweep": self.mixed_sweep.to_dict() if self.mixed_sweep is not None else None,
            "cases": [
                {
                    "name": case.name,
                    "tp": case.tp,
                    "fp": case.fp,
                    "fn": case.fn,
                    "predictionCount": len(case.predictions),
                    "falsePositives": [asdict(item) for item in case.false_positives],
                    "falseNegatives": [asdict(item) for item in case.false_negatives],
                    "coverageMisses": case.coverage_misses,
                }
                for case in self.cases
            ],
        }


@dataclass(slots=True)
class SweepReport:
    name: str
    case_count: int = 0
    tp: int = 0
    fp: int = 0
    fn: int = 0
    failures: list[str] = field(default_factory=list)

    @property
    def precision(self) -> float:
        denominator = self.tp + self.fp
        return self.tp / denominator if denominator else 1.0

    @property
    def recall(self) -> float:
        denominator = self.tp + self.fn
        return self.tp / denominator if denominator else 1.0

    @property
    def passed(self) -> bool:
        return self.precision == 1.0 and self.recall == 1.0

    def summary(self) -> str:
        return (
            f"cases={self.case_count} TP={self.tp} FP={self.fp} FN={self.fn} "
            f"Precision={self.precision:.4f} Recall={self.recall:.4f}"
        )

    def diagnostics(self) -> str:
        lines = [f"{self.name}: {self.summary()}"]
        lines.extend(f"  {failure}" for failure in self.failures[:80])
        if len(self.failures) > 80:
            lines.append(f"  ... {len(self.failures) - 80} more failures")
        return "\n".join(lines)

    def to_dict(self) -> dict[str, object]:
        return {
            "name": self.name,
            "caseCount": self.case_count,
            "tp": self.tp,
            "fp": self.fp,
            "fn": self.fn,
            "precision": self.precision,
            "recall": self.recall,
            "passed": self.passed,
            "failures": self.failures,
        }


class DocxPackage:
    """Small in-memory OOXML editor used only by the regression corpus."""

    def __init__(self, source: Path) -> None:
        with zipfile.ZipFile(source) as archive:
            self.entries = {name: archive.read(name) for name in archive.namelist()}

    def xml(self, name: str) -> etree._Element:
        return etree.fromstring(self.entries[name])

    def set_xml(self, name: str, root: etree._Element) -> None:
        self.entries[name] = etree.tostring(
            root,
            xml_declaration=True,
            encoding="UTF-8",
            standalone=True,
        )

    def write(self, destination: Path) -> None:
        destination.parent.mkdir(parents=True, exist_ok=True)
        # Fixed ZipInfo metadata makes repeated corpus generation byte-for-byte stable.
        with zipfile.ZipFile(destination, "w") as archive:
            for name in sorted(self.entries):
                info = zipfile.ZipInfo(name, date_time=(2020, 1, 1, 0, 0, 0))
                info.compress_type = zipfile.ZIP_DEFLATED
                info.external_attr = 0o600 << 16
                archive.writestr(info, self.entries[name])


def locate_template(explicit: str | Path | None = None) -> Path:
    if explicit:
        candidate = Path(explicit).expanduser().resolve()
    elif os.environ.get("WORD_DIFF_TEMPLATE"):
        candidate = Path(os.environ["WORD_DIFF_TEMPLATE"]).expanduser().resolve()
    else:
        project = Path(__file__).resolve().parents[1]
        candidate = project.parents[1] / TEMPLATE_NAME
    if not candidate.is_file():
        raise FileNotFoundError(
            f"Core regression template not found: {candidate}. "
            "Set WORD_DIFF_TEMPLATE to its absolute path."
        )
    return candidate


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _paragraph_text(paragraph: etree._Element, *, include_text_boxes: bool = False) -> str:
    pieces: list[str] = []
    for node in paragraph.iter():
        if not include_text_boxes and any(
            etree.QName(ancestor).localname == "txbxContent"
            for ancestor in node.iterancestors()
            if ancestor is not paragraph
        ):
            continue
        name = etree.QName(node).localname
        if name == "t" and node.text:
            pieces.append(node.text)
        elif name == "tab":
            pieces.append("\t")
        elif name in {"br", "cr"}:
            pieces.append("\n")
    return "".join(pieces)


def _run_with_text(text: str) -> etree._Element:
    run = etree.Element(f"{W}r")
    for piece in re.split(r"(\t|\n)", text):
        if not piece:
            continue
        if piece == "\t":
            etree.SubElement(run, f"{W}tab")
        elif piece == "\n":
            etree.SubElement(run, f"{W}br")
        else:
            node = etree.SubElement(run, f"{W}t")
            if piece[:1].isspace() or piece[-1:].isspace():
                node.set(f"{{{XML_NS}}}space", "preserve")
            node.text = piece
    return run


def _paragraph(text: str) -> etree._Element:
    paragraph = etree.Element(f"{W}p")
    paragraph.append(_run_with_text(text))
    return paragraph


def _set_paragraph_text(paragraph: etree._Element, text: str) -> None:
    properties = paragraph.find(f"{W}pPr")
    for child in list(paragraph):
        if child is not properties:
            paragraph.remove(child)
    paragraph.append(_run_with_text(text))


def _find_paragraph(
    root: etree._Element,
    text: str,
    *,
    occurrence: int = 0,
    include_text_boxes: bool = False,
) -> etree._Element:
    matches = [
        paragraph
        for paragraph in root.xpath(".//w:p", namespaces=NS)
        if _paragraph_text(paragraph, include_text_boxes=include_text_boxes) == text
    ]
    if occurrence >= len(matches):
        raise AssertionError(f"Paragraph {text!r} occurrence {occurrence} not found")
    return matches[occurrence]


def _replace_paragraph(
    package: DocxPackage,
    old: str,
    new: str,
    *,
    part: str = "word/document.xml",
    occurrence: int = 0,
) -> None:
    root = package.xml(part)
    paragraph = _find_paragraph(root, old, occurrence=occurrence)
    _set_paragraph_text(paragraph, new)
    package.set_xml(part, root)


def replace(old: str, new: str, *, occurrence: int = 0, part: str = "word/document.xml") -> Mutator:
    return lambda package: _replace_paragraph(
        package,
        old,
        new,
        part=part,
        occurrence=occurrence,
    )


def _body(root: etree._Element) -> etree._Element:
    bodies = root.xpath("./w:body", namespaces=NS)
    if not bodies:
        raise AssertionError("document.xml has no w:body")
    return bodies[0]


def _append_before_section(body: etree._Element, element: etree._Element) -> None:
    section = body.find(f"{W}sectPr")
    if section is None:
        body.append(element)
    else:
        body.insert(body.index(section), element)


def append_paragraph(text: str) -> Mutator:
    def mutate(package: DocxPackage) -> None:
        root = package.xml("word/document.xml")
        _append_before_section(_body(root), _paragraph(text))
        package.set_xml("word/document.xml", root)

    return mutate


def fill_first_body_paragraph(text: str) -> Mutator:
    def mutate(package: DocxPackage) -> None:
        root = package.xml("word/document.xml")
        direct_paragraphs = _body(root).xpath("./w:p", namespaces=NS)
        # The template's p[1] contains layout spaces. It is logically empty to the
        # production parser, so locate by normalized content instead of raw XML.
        empty = next(
            (paragraph for paragraph in direct_paragraphs if not normalize_text(_paragraph_text(paragraph))),
            None,
        )
        if empty is None:
            raise AssertionError("Expected a logically empty direct body paragraph")
        _set_paragraph_text(empty, text)
        package.set_xml("word/document.xml", root)

    return mutate


def split_runs(text: str, split_at: int) -> Mutator:
    def mutate(package: DocxPackage) -> None:
        root = package.xml("word/document.xml")
        paragraph = _find_paragraph(root, text)
        properties = paragraph.find(f"{W}pPr")
        for child in list(paragraph):
            if child is not properties:
                paragraph.remove(child)
        first = _run_with_text(text[:split_at])
        second = _run_with_text(text[split_at:])
        run_properties = etree.Element(f"{W}rPr")
        etree.SubElement(run_properties, f"{W}i")
        second.insert(0, run_properties)
        paragraph.extend((first, second))
        package.set_xml("word/document.xml", root)

    return mutate


def add_bold_format(text: str, *, occurrence: int = 0) -> Mutator:
    def mutate(package: DocxPackage) -> None:
        root = package.xml("word/document.xml")
        paragraph = _find_paragraph(root, text, occurrence=occurrence)
        runs = paragraph.xpath(".//w:r", namespaces=NS)
        if not runs:
            raise AssertionError(f"Paragraph {text!r} has no runs")
        run_properties = runs[0].find(f"{W}rPr")
        if run_properties is None:
            run_properties = etree.Element(f"{W}rPr")
            runs[0].insert(0, run_properties)
        etree.SubElement(run_properties, f"{W}b")
        package.set_xml("word/document.xml", root)

    return mutate


def add_page_break_before(text: str) -> Mutator:
    def mutate(package: DocxPackage) -> None:
        root = package.xml("word/document.xml")
        paragraph = _find_paragraph(root, text)
        properties = paragraph.find(f"{W}pPr")
        if properties is None:
            properties = etree.Element(f"{W}pPr")
            paragraph.insert(0, properties)
        etree.SubElement(properties, f"{W}pageBreakBefore")
        package.set_xml("word/document.xml", root)

    return mutate


def append_split_paragraphs(parts: tuple[str, ...]) -> Mutator:
    def mutate(package: DocxPackage) -> None:
        root = package.xml("word/document.xml")
        body = _body(root)
        for part in parts:
            _append_before_section(body, _paragraph(part))
        package.set_xml("word/document.xml", root)

    return mutate


def append_simple_table(rows: tuple[str, ...]) -> Mutator:
    def mutate(package: DocxPackage) -> None:
        root = package.xml("word/document.xml")
        table = etree.Element(f"{W}tbl")
        for value in rows:
            row = etree.SubElement(table, f"{W}tr")
            cell = etree.SubElement(row, f"{W}tc")
            cell.append(_paragraph(value))
        _append_before_section(_body(root), table)
        package.set_xml("word/document.xml", root)

    return mutate


def append_nested_table(value: str) -> Mutator:
    def mutate(package: DocxPackage) -> None:
        root = package.xml("word/document.xml")
        outer = etree.Element(f"{W}tbl")
        outer_row = etree.SubElement(outer, f"{W}tr")
        outer_cell = etree.SubElement(outer_row, f"{W}tc")
        outer_cell.append(_paragraph("NESTED OUTER ANCHOR"))
        inner = etree.SubElement(outer_cell, f"{W}tbl")
        inner_row = etree.SubElement(inner, f"{W}tr")
        inner_cell = etree.SubElement(inner_row, f"{W}tc")
        inner_cell.append(_paragraph(value))
        _append_before_section(_body(root), outer)
        package.set_xml("word/document.xml", root)

    return mutate


def append_sdt_wrapped_table(value: str, *, wraps: str) -> Mutator:
    if wraps not in {"row", "cell"}:
        raise ValueError(wraps)

    def mutate(package: DocxPackage) -> None:
        root = package.xml("word/document.xml")
        table = etree.Element(f"{W}tbl")
        if wraps == "row":
            control = etree.SubElement(table, f"{W}sdt")
            content = etree.SubElement(control, f"{W}sdtContent")
            row = etree.SubElement(content, f"{W}tr")
            cell = etree.SubElement(row, f"{W}tc")
        else:
            row = etree.SubElement(table, f"{W}tr")
            control = etree.SubElement(row, f"{W}sdt")
            content = etree.SubElement(control, f"{W}sdtContent")
            cell = etree.SubElement(content, f"{W}tc")
        cell.append(_paragraph(value))
        _append_before_section(_body(root), table)
        package.set_xml("word/document.xml", root)

    return mutate


def append_alternate_content_text_box(text: str) -> Mutator:
    """Add equivalent DrawingML/VML branches; only one branch is visible in Word."""

    mc_ns = "http://schemas.openxmlformats.org/markup-compatibility/2006"
    wp_ns = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
    a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    wps_ns = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"

    def box_content(parent: etree._Element) -> None:
        content = etree.SubElement(parent, f"{W}txbxContent")
        content.append(_paragraph(text))

    def mutate(package: DocxPackage) -> None:
        root = package.xml("word/document.xml")
        paragraph = etree.Element(
            f"{W}p",
            nsmap={"w": W_NS, "mc": mc_ns, "wp": wp_ns, "a": a_ns, "wps": wps_ns, "v": V_NS},
        )
        alternate = etree.SubElement(paragraph, f"{{{mc_ns}}}AlternateContent")
        choice = etree.SubElement(alternate, f"{{{mc_ns}}}Choice")
        choice.set("Requires", "wps")
        drawing = etree.SubElement(choice, f"{W}drawing")
        inline = etree.SubElement(drawing, f"{{{wp_ns}}}inline")
        graphic = etree.SubElement(inline, f"{{{a_ns}}}graphic")
        graphic_data = etree.SubElement(graphic, f"{{{a_ns}}}graphicData")
        graphic_data.set("uri", wps_ns)
        shape_choice = etree.SubElement(graphic_data, f"{{{wps_ns}}}wsp")
        textbox_choice = etree.SubElement(shape_choice, f"{{{wps_ns}}}txbx")
        box_content(textbox_choice)
        fallback = etree.SubElement(alternate, f"{{{mc_ns}}}Fallback")
        pict = etree.SubElement(fallback, f"{W}pict")
        shape = etree.SubElement(pict, f"{{{V_NS}}}shape")
        textbox = etree.SubElement(shape, f"{{{V_NS}}}textbox")
        box_content(textbox)
        _append_before_section(_body(root), paragraph)
        package.set_xml("word/document.xml", root)

    return mutate


def append_visible_special(kind: str, value: str) -> Mutator:
    if kind not in {"sym", "noBreakHyphen", "softHyphen"}:
        raise ValueError(kind)

    def mutate(package: DocxPackage) -> None:
        root = package.xml("word/document.xml")
        paragraph = etree.Element(f"{W}p")
        run = etree.SubElement(paragraph, f"{W}r")
        prefix = etree.SubElement(run, f"{W}t")
        prefix.text = "SPECIAL-BEGIN"
        special = etree.SubElement(run, f"{W}{kind}")
        if kind == "sym":
            special.set(f"{W}font", "Arial")
            special.set(f"{W}char", f"{ord(value):04X}")
        suffix = etree.SubElement(run, f"{W}t")
        suffix.text = "SPECIAL-END"
        _append_before_section(_body(root), paragraph)
        package.set_xml("word/document.xml", root)

    return mutate


def add_header_or_footer(kind: str, text: str) -> Mutator:
    if kind not in {"header", "footer"}:
        raise ValueError(kind)

    def mutate(package: DocxPackage) -> None:
        part_name = f"word/{kind}99.xml"
        root_name = "hdr" if kind == "header" else "ftr"
        root = etree.Element(f"{W}{root_name}", nsmap={"w": W_NS})
        root.append(_paragraph(text))
        package.set_xml(part_name, root)

        rels = package.xml("word/_rels/document.xml.rels")
        relationship_id = f"rIdQuality{kind.title()}"
        relationship = etree.SubElement(rels, f"{{{PKG_REL_NS}}}Relationship")
        relationship.set("Id", relationship_id)
        relationship.set(
            "Type",
            f"http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}",
        )
        relationship.set("Target", f"{kind}99.xml")
        package.set_xml("word/_rels/document.xml.rels", rels)

        content_types = package.xml("[Content_Types].xml")
        override = etree.SubElement(content_types, f"{{{CONTENT_TYPES_NS}}}Override")
        override.set("PartName", f"/word/{kind}99.xml")
        override.set(
            "ContentType",
            f"application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml",
        )
        package.set_xml("[Content_Types].xml", content_types)

        document = package.xml("word/document.xml")
        sections = document.xpath(".//w:sectPr", namespaces=NS)
        if not sections:
            raise AssertionError("Template has no section properties")
        reference = etree.Element(f"{W}{kind}Reference")
        reference.set(f"{W}type", "default")
        reference.set(f"{{{R_NS}}}id", relationship_id)
        sections[-1].insert(0, reference)
        package.set_xml("word/document.xml", document)

    return mutate


def append_note(kind: str, text: str) -> Mutator:
    if kind not in {"footnote", "endnote"}:
        raise ValueError(kind)

    def mutate(package: DocxPackage) -> None:
        part = f"word/{kind}s.xml"
        root = package.xml(part)
        note = etree.SubElement(root, f"{W}{kind}")
        note.set(f"{W}id", "99")
        note.append(_paragraph(text))
        package.set_xml(part, root)

    return mutate


def append_text_box(text: str) -> Mutator:
    def mutate(package: DocxPackage) -> None:
        root = package.xml("word/document.xml")
        paragraph = etree.Element(f"{W}p")
        run = etree.SubElement(paragraph, f"{W}r")
        pict = etree.SubElement(run, f"{W}pict")
        shape = etree.SubElement(pict, f"{{{V_NS}}}shape")
        textbox = etree.SubElement(shape, f"{{{V_NS}}}textbox")
        content = etree.SubElement(textbox, f"{W}txbxContent")
        content.append(_paragraph(text))
        _append_before_section(_body(root), paragraph)
        package.set_xml("word/document.xml", root)

    return mutate


def append_hyperlink(text: str) -> Mutator:
    def mutate(package: DocxPackage) -> None:
        root = package.xml("word/document.xml")
        paragraph = etree.Element(f"{W}p")
        hyperlink = etree.SubElement(paragraph, f"{W}hyperlink")
        hyperlink.set(f"{{{R_NS}}}id", "rIdQualityLink")
        hyperlink.append(_run_with_text(text))
        _append_before_section(_body(root), paragraph)
        package.set_xml("word/document.xml", root)

        rels = package.xml("word/_rels/document.xml.rels")
        relationship = etree.SubElement(rels, f"{{{PKG_REL_NS}}}Relationship")
        relationship.set("Id", "rIdQualityLink")
        relationship.set(
            "Type",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        )
        relationship.set("Target", "https://example.invalid/quality")
        relationship.set("TargetMode", "External")
        package.set_xml("word/_rels/document.xml.rels", rels)

    return mutate


def append_content_control(text: str) -> Mutator:
    def mutate(package: DocxPackage) -> None:
        root = package.xml("word/document.xml")
        control = etree.Element(f"{W}sdt")
        content = etree.SubElement(control, f"{W}sdtContent")
        content.append(_paragraph(text))
        _append_before_section(_body(root), control)
        package.set_xml("word/document.xml", root)

    return mutate


def append_revision(inserted_text: str) -> Mutator:
    def mutate(package: DocxPackage) -> None:
        root = package.xml("word/document.xml")
        paragraph = etree.Element(f"{W}p")
        deleted = etree.SubElement(paragraph, f"{W}del")
        deleted_run = etree.SubElement(deleted, f"{W}r")
        deleted_text = etree.SubElement(deleted_run, f"{W}delText")
        deleted_text.text = "REVISION DELETED TEXT"
        inserted = etree.SubElement(paragraph, f"{W}ins")
        inserted.append(_run_with_text(inserted_text))
        _append_before_section(_body(root), paragraph)
        package.set_xml("word/document.xml", root)

    return mutate


def _edit(
    name: str,
    diff_type: str,
    left_text: str,
    right_text: str,
    *,
    part: str = "document",
    kind: str = "table_cell",
    left_path: str = "",
    right_path: str = "",
) -> ExpectedEdit:
    return ExpectedEdit(
        name,
        diff_type,
        part,
        kind,
        left_text,
        right_text,
        left_path,
        right_path,
    )


def build_cases(template: Path) -> list[CorpusCase]:
    parsed = DocxParser().parse(template)
    superlong_original = next(
        block.text for block in parsed.blocks if block.text.startswith("本单位自愿申请中国银行企业网银")
    )
    superlong_value = "超长填写内容：" + "甲乙丙丁戊己庚辛，ABC-2026；" * 45
    long_value = "LONG-ACCOUNT-" + "1234567890" * 12
    second_phone_path = "document/body[1]/tbl[2]/tr[17]/tc[4]/p[1]"

    return [
        CorpusCase("invariant_identical_copy"),
        CorpusCase(
            "invariant_run_split_and_format",
            right_mutators=(split_runs("华为技术有限公司", 6),),
        ),
        CorpusCase(
            "invariant_pure_format",
            right_mutators=(add_bold_format("\t李四"),),
        ),
        CorpusCase(
            "invariant_page_break_format",
            right_mutators=(add_page_break_before("授权模式释义"),),
        ),
        CorpusCase(
            "invariant_paragraph_split",
            left_mutators=(append_paragraph("SPLIT ALPHA BETA"),),
            right_mutators=(append_split_paragraphs(("SPLIT ALPHA", "BETA")),),
        ),
        CorpusCase(
            "invariant_exact_content_move",
            left_mutators=(append_split_paragraphs(("MOVE ALPHA", "MOVE BETA", "MOVE OMEGA")),),
            right_mutators=(append_split_paragraphs(("MOVE BETA", "MOVE ALPHA", "MOVE OMEGA")),),
        ),
        CorpusCase(
            "table_first_row_short_replace",
            right_mutators=(replace("华为技术有限公司", "深圳示例科技有限公司"),),
            expected=(_edit("unit", "modify", "华为技术有限公司", "深圳示例科技有限公司"),),
        ),
        CorpusCase(
            "table_middle_short_replace",
            right_mutators=(replace("\t李四", "\t王小明"),),
            expected=(_edit("name", "modify", "李四", "王小明"),),
        ),
        CorpusCase(
            "table_short_to_long_value",
            right_mutators=(replace("18812341234", long_value),),
            expected=(_edit("phone-long", "modify", "18812341234", long_value),),
        ),
        CorpusCase(
            "table_multiline_value",
            right_mutators=(replace("\t李五", "\t甲乙\n丙丁\n戊己"),),
            expected=(_edit("multiline", "modify", "李五", "甲乙\n丙丁\n戊己"),),
        ),
        CorpusCase(
            "table_unicode_and_punctuation",
            right_mutators=(replace("身份证", "护照№ＡＢＣ－２０２６／✓", occurrence=1),),
            # The source run starts with w:sym char=0052, rendered as "R" in
            # Word's PDF text layer, so it is part of the visible left value.
            expected=(_edit("unicode", "modify", "R身份证", "护照№ＡＢＣ－２０２６／✓"),),
        ),
        CorpusCase(
            "table_blank_fill",
            right_mutators=(replace("日累计限额（元）：                ", "日累计限额（元）： 500000.00"),),
            # Short labelled fields are intentionally reported as one logical field edit.
            expected=(
                _edit(
                    "blank-fill",
                    "modify",
                    "日累计限额（元）：",
                    "日累计限额（元）： 500000.00",
                ),
            ),
        ),
        CorpusCase(
            "table_repeated_text_second_occurrence",
            right_mutators=(replace("□关闭手机", "☑关闭手机", occurrence=1),),
            expected=(
                _edit(
                    "repeated-checkbox",
                    "modify",
                    "□关闭手机",
                    "☑关闭手机",
                    left_path=second_phone_path,
                    right_path=second_phone_path,
                ),
            ),
        ),
        CorpusCase(
            "body_short_replace",
            right_mutators=(replace("授权模式释义", "授权模式说明（2026版）"),),
            expected=(
                _edit(
                    "body-heading",
                    "modify",
                    "授权模式释义",
                    "授权模式说明（2026版）",
                    kind="paragraph",
                ),
            ),
        ),
        CorpusCase(
            "body_superlong_replace",
            right_mutators=(replace(superlong_original, superlong_value),),
            expected=(
                _edit(
                    "superlong",
                    "modify",
                    superlong_original,
                    superlong_value,
                    kind="table_cell",
                ),
            ),
        ),
        CorpusCase(
            "body_beginning_empty_to_short",
            right_mutators=(fill_first_body_paragraph("BEGINNING USER VALUE"),),
            expected=(
                _edit(
                    "beginning-add",
                    "add",
                    "",
                    "BEGINNING USER VALUE",
                    kind="paragraph",
                    right_path="document/body[1]/p[1]",
                ),
            ),
        ),
        CorpusCase(
            "body_middle_delete",
            right_mutators=(replace("平台类服务：PA集中采购。", ""),),
            expected=(
                _edit(
                    "middle-delete",
                    "delete",
                    "平台类服务：PA集中采购。",
                    "",
                    kind="paragraph",
                ),
            ),
        ),
        CorpusCase(
            "body_end_add_with_whitespace",
            right_mutators=(append_paragraph("END USER VALUE：含 空格\tTAB"),),
            expected=(
                _edit(
                    "end-add",
                    "add",
                    "",
                    "END USER VALUE：含 空格\tTAB",
                    kind="paragraph",
                ),
            ),
        ),
        CorpusCase(
            "multiple_simultaneous_fields",
            right_mutators=(
                replace("\t李四", "\t赵甲"),
                replace("\t李五", "\t钱乙"),
                replace("\t12345678990", "\t13900000000"),
            ),
            expected=(
                _edit("multi-1", "modify", "李四", "赵甲"),
                _edit("multi-2", "modify", "李五", "钱乙"),
                _edit("multi-3", "modify", "12345678990", "13900000000"),
            ),
        ),
        CorpusCase(
            "same_cell_multiple_paragraphs",
            right_mutators=(
                replace("□关闭手机", "☑关闭手机", occurrence=0),
                replace("□关闭微银行", "☑关闭微银行", occurrence=0),
            ),
            expected=(
                _edit("cell-p1", "modify", "□关闭手机", "☑关闭手机"),
                _edit("cell-p2", "modify", "□关闭微银行", "☑关闭微银行"),
            ),
        ),
        CorpusCase(
            "whole_table_row_add",
            left_mutators=(append_simple_table(("ROW ANCHOR A", "ROW ANCHOR C")),),
            right_mutators=(append_simple_table(("ROW ANCHOR A", "ROW USER VALUE B", "ROW ANCHOR C")),),
            expected=(_edit("row-add", "add", "", "ROW USER VALUE B"),),
        ),
        CorpusCase(
            "nested_table_modify",
            left_mutators=(append_nested_table("NESTED BASE"),),
            right_mutators=(append_nested_table("NESTED USER VALUE"),),
            expected=(_edit("nested", "modify", "NESTED BASE", "NESTED USER VALUE"),),
        ),
        CorpusCase(
            "sdt_wrapped_table_row_modify",
            left_mutators=(append_sdt_wrapped_table("SDT ROW BASE", wraps="row"),),
            right_mutators=(append_sdt_wrapped_table("SDT ROW USER VALUE", wraps="row"),),
            expected=(_edit("sdt-row", "modify", "SDT ROW BASE", "SDT ROW USER VALUE"),),
        ),
        CorpusCase(
            "sdt_wrapped_table_cell_modify",
            left_mutators=(append_sdt_wrapped_table("SDT CELL BASE", wraps="cell"),),
            right_mutators=(append_sdt_wrapped_table("SDT CELL USER VALUE", wraps="cell"),),
            expected=(_edit("sdt-cell", "modify", "SDT CELL BASE", "SDT CELL USER VALUE"),),
        ),
        CorpusCase(
            "header_modify",
            left_mutators=(add_header_or_footer("header", "HEADER BASE"),),
            right_mutators=(add_header_or_footer("header", "HEADER USER VALUE"),),
            expected=(
                _edit("header", "modify", "HEADER BASE", "HEADER USER VALUE", part="header99", kind="header"),
            ),
        ),
        CorpusCase(
            "footer_modify",
            left_mutators=(add_header_or_footer("footer", "FOOTER BASE"),),
            right_mutators=(add_header_or_footer("footer", "FOOTER USER VALUE"),),
            expected=(
                _edit("footer", "modify", "FOOTER BASE", "FOOTER USER VALUE", part="footer99", kind="footer"),
            ),
        ),
        CorpusCase(
            "text_box_modify",
            left_mutators=(append_text_box("TEXT BOX BASE"),),
            right_mutators=(append_text_box("TEXT BOX USER VALUE"),),
            expected=(
                _edit("text-box", "modify", "TEXT BOX BASE", "TEXT BOX USER VALUE", kind="text_box"),
            ),
        ),
        CorpusCase(
            "alternate_content_text_box_single_visible_copy",
            left_mutators=(append_alternate_content_text_box("ALTERNATE BOX BASE"),),
            right_mutators=(append_alternate_content_text_box("ALTERNATE BOX USER VALUE"),),
            expected=(
                _edit(
                    "alternate-box",
                    "modify",
                    "ALTERNATE BOX BASE",
                    "ALTERNATE BOX USER VALUE",
                    kind="text_box",
                ),
            ),
        ),
        CorpusCase(
            "footnote_modify",
            left_mutators=(append_note("footnote", "FOOTNOTE BASE"),),
            right_mutators=(append_note("footnote", "FOOTNOTE USER VALUE"),),
            expected=(
                _edit("footnote", "modify", "FOOTNOTE BASE", "FOOTNOTE USER VALUE", part="footnotes", kind="footnote"),
            ),
        ),
        CorpusCase(
            "endnote_modify",
            left_mutators=(append_note("endnote", "ENDNOTE BASE"),),
            right_mutators=(append_note("endnote", "ENDNOTE USER VALUE"),),
            expected=(
                _edit("endnote", "modify", "ENDNOTE BASE", "ENDNOTE USER VALUE", part="endnotes", kind="endnote"),
            ),
        ),
        CorpusCase(
            "hyperlink_modify",
            left_mutators=(append_hyperlink("HYPERLINK BASE"),),
            right_mutators=(append_hyperlink("HYPERLINK USER VALUE"),),
            expected=(_edit("hyperlink", "modify", "HYPERLINK BASE", "HYPERLINK USER VALUE", kind="paragraph"),),
        ),
        CorpusCase(
            "content_control_modify",
            left_mutators=(append_content_control("CONTENT CONTROL BASE"),),
            right_mutators=(append_content_control("CONTENT CONTROL USER VALUE"),),
            expected=(_edit("sdt", "modify", "CONTENT CONTROL BASE", "CONTENT CONTROL USER VALUE", kind="paragraph"),),
        ),
        CorpusCase(
            "tracked_revision_modify",
            left_mutators=(append_revision("REVISION BASE"),),
            right_mutators=(append_revision("REVISION USER VALUE"),),
            expected=(_edit("revision", "modify", "REVISION BASE", "REVISION USER VALUE", kind="paragraph"),),
        ),
        CorpusCase(
            "visible_no_break_hyphen_to_soft_hyphen",
            left_mutators=(append_visible_special("noBreakHyphen", "‑"),),
            right_mutators=(append_visible_special("softHyphen", "\u00ad"),),
            # Short fields are intentionally emitted as one logical edit.
            expected=(
                _edit(
                    "special-hyphen",
                    "modify",
                    "SPECIAL-BEGIN‑SPECIAL-END",
                    "SPECIAL-BEGIN\u00adSPECIAL-END",
                    kind="paragraph",
                ),
            ),
        ),
        CorpusCase(
            "visible_symbol_modify",
            left_mutators=(append_visible_special("sym", "A"),),
            right_mutators=(append_visible_special("sym", "B"),),
            expected=(
                _edit(
                    "symbol",
                    "modify",
                    "SPECIAL-BEGINASPECIAL-END",
                    "SPECIAL-BEGINBSPECIAL-END",
                    kind="paragraph",
                ),
            ),
        ),
    ]


def _write_variant(template: Path, destination: Path, mutators: Iterable[Mutator]) -> None:
    mutators = tuple(mutators)
    if not mutators:
        destination.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(template, destination)
        return
    package = DocxPackage(template)
    for mutator in mutators:
        mutator(package)
    package.write(destination)


def generate_corpus(template: Path, output_dir: Path) -> list[GeneratedCase]:
    output_dir.mkdir(parents=True, exist_ok=True)
    generated: list[GeneratedCase] = []
    for case in build_cases(template):
        left = output_dir / f"{case.name}.left.docx"
        right = output_dir / f"{case.name}.right.docx"
        _write_variant(template, left, case.left_mutators)
        _write_variant(template, right, case.right_mutators)
        generated.append(GeneratedCase(case, left, right))
    return generated


def _side_values(blocks: list[DocumentBlock], indices: tuple[int, ...], attribute: str) -> tuple[str, ...]:
    return tuple(dict.fromkeys(str(getattr(blocks[index], attribute)) for index in indices))


def predict(left: ParsedDocument, right: ParsedDocument) -> list[Prediction]:
    predictions: list[Prediction] = []
    for alignment in match_blocks(left.blocks, right.blocks):
        if alignment.relation == "same":
            continue
        for span in build_diff_spans(alignment, left.blocks, right.blocks):
            if span.diff_type == "same":
                continue
            predictions.append(
                Prediction(
                    "modify" if span.diff_type == "modify_paragraph" else span.diff_type,
                    span.left_text,
                    span.right_text,
                    _side_values(left.blocks, alignment.left_indices, "part"),
                    _side_values(right.blocks, alignment.right_indices, "part"),
                    _side_values(left.blocks, alignment.left_indices, "kind"),
                    _side_values(right.blocks, alignment.right_indices, "kind"),
                    _side_values(left.blocks, alignment.left_indices, "path"),
                    _side_values(right.blocks, alignment.right_indices, "path"),
                )
            )
    return predictions


def _prediction_matches(expected: ExpectedEdit, prediction: Prediction) -> bool:
    if expected.diff_type != prediction.diff_type:
        return False
    if normalize_text(expected.left_text) != normalize_text(prediction.left_text):
        return False
    if normalize_text(expected.right_text) != normalize_text(prediction.right_text):
        return False

    if expected.left_text:
        if expected.part not in prediction.left_parts or expected.kind not in prediction.left_kinds:
            return False
        if expected.left_path and expected.left_path not in prediction.left_paths:
            return False
    if expected.right_text:
        if expected.part not in prediction.right_parts or expected.kind not in prediction.right_kinds:
            return False
        if expected.right_path and expected.right_path not in prediction.right_paths:
            return False
    return True


def _maximum_matches(expected: tuple[ExpectedEdit, ...], predictions: list[Prediction]) -> list[tuple[int, int]]:
    """Maximum bipartite matching prevents duplicate predictions inflating TP."""

    adjacency = [
        [index for index, prediction in enumerate(predictions) if _prediction_matches(event, prediction)]
        for event in expected
    ]
    prediction_to_event: dict[int, int] = {}

    def assign(event_index: int, visited: set[int]) -> bool:
        for prediction_index in adjacency[event_index]:
            if prediction_index in visited:
                continue
            visited.add(prediction_index)
            current = prediction_to_event.get(prediction_index)
            if current is None or assign(current, visited):
                prediction_to_event[prediction_index] = event_index
                return True
        return False

    for event_index in range(len(expected)):
        assign(event_index, set())
    return sorted((event_index, prediction_index) for prediction_index, event_index in prediction_to_event.items())


def _block_covers(block: DocumentBlock, expected: ExpectedEdit, side: str) -> bool:
    text = expected.left_text if side == "left" else expected.right_text
    path = expected.left_path if side == "left" else expected.right_path
    return (
        block.part == expected.part
        and block.kind == expected.kind
        and (not path or block.path == path)
        and normalize_text(text) in normalize_text(block.text)
    )


def _coverage_misses(
    case: CorpusCase,
    left: ParsedDocument,
    right: ParsedDocument,
) -> list[str]:
    misses: list[str] = []
    for event in case.expected:
        if event.left_text and not any(_block_covers(block, event, "left") for block in left.blocks):
            misses.append(f"{case.name}/{event.name}: left {event.part}:{event.kind}")
        if event.right_text and not any(_block_covers(block, event, "right") for block in right.blocks):
            misses.append(f"{case.name}/{event.name}: right {event.part}:{event.kind}")
    return misses


def score_case(generated: GeneratedCase, parser: DocxParser | None = None) -> CaseScore:
    parser = parser or DocxParser()
    left = parser.parse(generated.left_path)
    right = parser.parse(generated.right_path)
    predictions = predict(left, right)
    matches = _maximum_matches(generated.definition.expected, predictions)
    matched_expected = {event_index for event_index, _ in matches}
    matched_predictions = {prediction_index for _, prediction_index in matches}
    false_positives = [
        prediction for index, prediction in enumerate(predictions) if index not in matched_predictions
    ]
    false_negatives = [
        event
        for index, event in enumerate(generated.definition.expected)
        if index not in matched_expected
    ]
    return CaseScore(
        name=generated.definition.name,
        tp=len(matches),
        fp=len(false_positives),
        fn=len(false_negatives),
        predictions=predictions,
        false_positives=false_positives,
        false_negatives=false_negatives,
        coverage_misses=_coverage_misses(generated.definition, left, right),
    )


def _replace_block_text(block: DocumentBlock, text: str) -> DocumentBlock:
    return dataclass_replace(
        block,
        text=text,
        normalized=normalize_text(text),
        compact=compact_text(text),
        label=extract_label(text),
    )


def _reindex(blocks: list[DocumentBlock]) -> list[DocumentBlock]:
    return [dataclass_replace(block, order=index) for index, block in enumerate(blocks)]


def _parsed(blocks: list[DocumentBlock], name: str) -> ParsedDocument:
    return ParsedDocument(Path(name), blocks)


def _accumulate_sweep_case(
    report: SweepReport,
    label: str,
    expected: tuple[ExpectedEdit, ...],
    predictions: list[Prediction],
) -> None:
    matches = _maximum_matches(expected, predictions)
    matched_expected = {event_index for event_index, _ in matches}
    matched_predictions = {prediction_index for _, prediction_index in matches}
    fp = len(predictions) - len(matched_predictions)
    fn = len(expected) - len(matched_expected)
    report.case_count += 1
    report.tp += len(matches)
    report.fp += fp
    report.fn += fn
    if fp or fn:
        unmatched_paths = [
            prediction.left_paths or prediction.right_paths
            for index, prediction in enumerate(predictions)
            if index not in matched_predictions
        ]
        missing_paths = [
            event.left_path or event.right_path
            for index, event in enumerate(expected)
            if index not in matched_expected
        ]
        report.failures.append(
            f"{label}: FP={fp} FN={fn} expectedPaths={missing_paths} predictedPaths={unmatched_paths}"
        )


def run_position_sweep(parsed: ParsedDocument) -> SweepReport:
    """Exercise every block and every insertion gap without writing 911 DOCX files."""

    source = list(parsed.blocks)
    report = SweepReport("position-value-sweep")
    values = (
        "🧪短值✓",
        "🧪" * 180,
        "🧪" * 360 + "\n" + "🧬" * 360 + "／№ＡＢＣ－２０２６",
    )
    left = _parsed(source, "<sweep-left>")

    for index, block in enumerate(source):
        for value_index, value in enumerate(values):
            right_blocks = list(source)
            right_blocks[index] = _replace_block_text(block, value)
            expected = (
                _edit(
                    f"replace-{index}-{value_index}",
                    "modify",
                    block.text.strip(),
                    value,
                    part=block.part,
                    kind=block.kind,
                    left_path=block.path,
                    right_path=block.path,
                ),
            )
            _accumulate_sweep_case(
                report,
                f"replace block={index} variant={value_index}",
                expected,
                predict(left, _parsed(right_blocks, "<sweep-right>")),
            )

        right_blocks = source[:index] + source[index + 1 :]
        expected_delete = (
            _edit(
                f"delete-{index}",
                "delete",
                block.text.strip(),
                "",
                part=block.part,
                kind=block.kind,
                left_path=block.path,
            ),
        )
        _accumulate_sweep_case(
            report,
            f"delete block={index}",
            expected_delete,
            predict(left, _parsed(_reindex(right_blocks), "<sweep-right>")),
        )

    for gap in range(len(source) + 1):
        text = f"🧪新增间隙{gap}🧬"
        inserted = DocumentBlock(
            block_id=f"sweep-add-{gap}",
            path=f"document/sweep-gap[{gap}]",
            part="document",
            kind="paragraph",
            text=text,
            normalized=normalize_text(text),
            compact=compact_text(text),
            order=gap,
            label="",
            metadata={"sweepGap": gap},
        )
        right_blocks = _reindex(source[:gap] + [inserted] + source[gap:])
        expected_add = (
            _edit(
                f"add-{gap}",
                "add",
                "",
                text,
                kind="paragraph",
                right_path=inserted.path,
            ),
        )
        _accumulate_sweep_case(
            report,
            f"add gap={gap}",
            expected_add,
            predict(left, _parsed(right_blocks, "<sweep-right>")),
        )
    return report


def run_mixed_sweep(parsed: ParsedDocument, *, seed: int = 20260714, case_count: int = 1000) -> SweepReport:
    """Seeded multi-edit stress test; occurrence paths remain part of correctness."""

    source = list(parsed.blocks)
    left = _parsed(source, "<mixed-left>")
    randomizer = random.Random(seed)
    report = SweepReport(f"mixed-sweep-seed-{seed}")

    for case_index in range(case_count):
        edit_count = randomizer.randint(2, 8)
        selected = sorted(randomizer.sample(range(len(source)), edit_count))
        delete_indices: set[int] = set()
        replacements: dict[int, str] = {}
        expected: list[ExpectedEdit] = []
        for index in selected:
            block = source[index]
            if randomizer.random() < 0.42:
                delete_indices.add(index)
                expected.append(
                    _edit(
                        f"mixed-{case_index}-delete-{index}",
                        "delete",
                        block.text.strip(),
                        "",
                        part=block.part,
                        kind=block.kind,
                        left_path=block.path,
                    )
                )
            else:
                # One private-use character per source position is collision-free
                # within a case and absent from the historical template.
                text = chr(0xE000 + index) * (4 + case_index % 3)
                replacements[index] = text
                expected.append(
                    _edit(
                        f"mixed-{case_index}-modify-{index}",
                        "modify",
                        block.text.strip(),
                        text,
                        part=block.part,
                        kind=block.kind,
                        left_path=block.path,
                        right_path=block.path,
                    )
                )

        right_blocks = [
            _replace_block_text(block, replacements[index]) if index in replacements else block
            for index, block in enumerate(source)
            if index not in delete_indices
        ]
        _accumulate_sweep_case(
            report,
            f"mixed case={case_index} selected={selected}",
            tuple(expected),
            predict(left, _parsed(_reindex(right_blocks), "<mixed-right>")),
        )
    return report


def run_corpus(template: Path, output_dir: Path) -> CorpusReport:
    before = _sha256(template)
    generated = generate_corpus(template, output_dir)
    parser = DocxParser()
    scores = [score_case(case, parser) for case in generated]
    parsed_template = parser.parse(template)
    sweep = run_position_sweep(parsed_template)
    mixed_sweep = run_mixed_sweep(parsed_template)
    after = _sha256(template)
    return CorpusReport(str(template), before, after, scores, sweep, mixed_sweep)


def _parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Run the deterministic template Precision/Recall corpus.")
    parser.add_argument("--template", help="Core .docx template; defaults to workspace root sample.")
    parser.add_argument("--output", help="Directory for generated pairs and corpus-report.json.")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = _parse_args(argv)
    template = locate_template(args.template)
    if args.output:
        output = Path(args.output).expanduser().resolve()
    else:
        output = Path.cwd() / "qa-output" / "template-regression"
    report = run_corpus(template, output / "samples")
    report_path = output / "corpus-report.json"
    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text(json.dumps(report.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8")
    print(report.summary())
    print(f"Report: {report_path}")
    if not report.passed:
        print(report.diagnostics())
    return 0 if report.passed else 1


if __name__ == "__main__":
    raise SystemExit(main())
