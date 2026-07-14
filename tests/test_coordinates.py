from __future__ import annotations

import unittest

import fitz

from word_diff_tool.coordinates import PdfCoordinateIndex, _CharRef
from word_diff_tool.models import DocumentBlock


class ChunkCoordinateTests(unittest.TestCase):
    UNIT = "ABCDEFGHIJKLMNOPQRSTUVWX"

    @staticmethod
    def _block(
        text: str,
        *,
        part: str = "word/document.xml",
        kind: str = "paragraph",
        path: str = "/body/p[1]",
    ) -> DocumentBlock:
        return DocumentBlock(
            block_id="block-1",
            path=path,
            part=part,
            kind=kind,
            text=text,
            normalized=text,
            compact=text,
            order=1,
        )

    @staticmethod
    def _index(stream: str, *, page_size: int = 48) -> PdfCoordinateIndex:
        index = object.__new__(PdfCoordinateIndex)
        index.stream = stream
        index._max_order = 1
        index._block_cache = {}
        index.refs = []
        for offset, _ in enumerate(stream):
            page = offset // page_size
            line = (offset % page_size) // 24
            column = offset % 24
            index.refs.append(
                _CharRef(page, fitz.Rect(column * 5, line * 20, column * 5 + 4, line * 20 + 10))
            )
        return index

    def test_repeated_chunks_are_not_reused_when_pdf_text_is_truncated(self) -> None:
        target = self.UNIT * 5
        index = self._index(self.UNIT * 2)

        result = index._locate_by_chunks(self._block(target), target)

        self.assertEqual(result.rects, [])
        self.assertEqual(result.confidence, 0.0)
        self.assertEqual(result.method, "chunk_insufficient")

    def test_partial_match_uses_each_pdf_position_at_most_once(self) -> None:
        target = self.UNIT * 4
        index = self._index(self.UNIT * 2)

        result = index._locate_by_chunks(self._block(target), target)

        self.assertEqual(result.method, "chunk_character_map")
        self.assertAlmostEqual(result.confidence, 0.37 + 0.5 * 0.5)
        self.assertLess(result.confidence, 0.7)
        self.assertEqual({rect.y0 for _, rect in result.rects}, {0.0, 20.0})

    def test_coverage_counts_matched_target_characters(self) -> None:
        target = self.UNIT * 2 + "TAIL"
        index = self._index(self.UNIT * 2)

        result = index._locate_by_chunks(self._block(target), target)

        expected_coverage = 48 / len(target)
        self.assertEqual(result.method, "chunk_character_map")
        self.assertAlmostEqual(result.confidence, 0.37 + 0.5 * expected_coverage)
        self.assertLess(result.confidence, 0.87)

    def test_full_repeated_long_text_still_spans_pages(self) -> None:
        target = self.UNIT * 4
        index = self._index(target)

        result = index._locate_by_chunks(self._block(target), target)

        self.assertEqual(result.method, "chunk_character_map")
        self.assertAlmostEqual(result.confidence, 0.87)
        self.assertEqual({page for page, _ in result.rects}, {0, 1})

    def test_header_footer_table_cells_repeat_on_every_page(self) -> None:
        for part in ("header1", "footer1"):
            with self.subTest(part=part):
                index = self._index(self.UNIT * 2, page_size=len(self.UNIT))
                block = self._block(
                    self.UNIT,
                    part=part,
                    kind="table_cell",
                    path=f"{part}/tbl[1]/tr[1]/tc[1]/p[1]",
                )

                result = index._locate_block_slice(block, 0, len(self.UNIT))

                self.assertEqual(result.method, "repeated_header_footer")
                self.assertEqual({page for page, _ in result.rects}, {0, 1})

    def test_body_table_cell_selects_one_occurrence(self) -> None:
        index = self._index(self.UNIT * 2, page_size=len(self.UNIT))
        block = self._block(self.UNIT, part="document", kind="table_cell")

        result = index._locate_block_slice(block, 0, len(self.UNIT))

        self.assertEqual(result.method, "block_character_map")
        self.assertEqual({page for page, _ in result.rects}, {1})


if __name__ == "__main__":
    unittest.main()
