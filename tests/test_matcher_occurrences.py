from __future__ import annotations

import unittest

from word_diff_tool.matcher import _consolidate_structural_replacements, match_blocks
from word_diff_tool.models import Alignment, DocumentBlock


class RepeatedOccurrenceAlignmentTests(unittest.TestCase):
    @staticmethod
    def _block(path: str, text: str = "/") -> DocumentBlock:
        return DocumentBlock(
            block_id=path,
            path=path,
            part="document",
            kind="table_cell",
            text=text,
            normalized=text,
            compact=text,
            order=0,
        )

    def _assert_occurrence_paths(
        self,
        left_paths: list[str],
        right_paths: list[str],
        *,
        gap_relation: str,
        gap_path: str,
    ) -> list[Alignment]:
        left = [self._block(path) for path in left_paths]
        right = [self._block(path) for path in right_paths]

        alignments = match_blocks(left, right)

        self.assertEqual(
            [alignment.relation for alignment in alignments],
            ["same", "same", gap_relation],
        )
        same_paths = [
            (left[alignment.left_indices[0]].path, right[alignment.right_indices[0]].path)
            for alignment in alignments
            if alignment.relation == "same"
        ]
        self.assertEqual(same_paths, [(path, path) for path in sorted(set(left_paths) & set(right_paths))])
        gap = alignments[-1]
        gap_index = gap.left_indices[0] if gap_relation == "delete" else gap.right_indices[0]
        blocks = left if gap_relation == "delete" else right
        self.assertEqual(blocks[gap_index].path, gap_path)
        return alignments

    def test_delete_first_repeated_occurrence(self) -> None:
        alignments = self._assert_occurrence_paths(
            ["p0", "p1", "p2"], ["p1", "p2"], gap_relation="delete", gap_path="p0"
        )
        self.assertEqual(
            [(item.confidence, item.reason, item.segment_id) for item in alignments],
            [
                (1.0, "exact_sequence", "segment-0"),
                (1.0, "exact_sequence", "segment-0"),
                (0.95, "unmatched_left", "segment-1"),
            ],
        )

    def test_delete_middle_repeated_occurrence(self) -> None:
        self._assert_occurrence_paths(
            ["p0", "p1", "p2"], ["p0", "p2"], gap_relation="delete", gap_path="p1"
        )

    def test_delete_last_repeated_occurrence(self) -> None:
        self._assert_occurrence_paths(
            ["p0", "p1", "p2"], ["p0", "p1"], gap_relation="delete", gap_path="p2"
        )

    def test_delete_two_repeated_occurrences_before_the_remaining_one(self) -> None:
        left = [self._block(path) for path in ("p0", "p1", "p2")]
        right = [self._block("p2")]

        alignments = match_blocks(left, right)

        self.assertEqual([item.relation for item in alignments], ["same", "delete", "delete"])
        same = alignments[0]
        self.assertEqual(
            (left[same.left_indices[0]].path, right[same.right_indices[0]].path),
            ("p2", "p2"),
        )
        self.assertEqual(
            {left[item.left_indices[0]].path for item in alignments[1:]},
            {"p0", "p1"},
        )

    def test_add_first_repeated_occurrence(self) -> None:
        self._assert_occurrence_paths(
            ["p1", "p2"], ["p0", "p1", "p2"], gap_relation="add", gap_path="p0"
        )

    def test_add_middle_repeated_occurrence(self) -> None:
        self._assert_occurrence_paths(
            ["p0", "p2"], ["p0", "p1", "p2"], gap_relation="add", gap_path="p1"
        )

    def test_add_last_repeated_occurrence(self) -> None:
        self._assert_occurrence_paths(
            ["p0", "p1"], ["p0", "p1", "p2"], gap_relation="add", gap_path="p2"
        )

    def _assert_repeated_replacement(self, changed: int) -> Alignment:
        left = [self._block(f"p{index}") for index in range(3)]
        right = [self._block(f"p{index}", "X" if index == changed else "/") for index in range(3)]

        alignments = match_blocks(left, right)

        self.assertEqual(len(alignments), 3)
        self.assertEqual([item.relation for item in alignments].count("modify"), 1)
        self.assertNotIn("add", [item.relation for item in alignments])
        self.assertNotIn("delete", [item.relation for item in alignments])
        self.assertEqual(
            [
                (left[item.left_indices[0]].path, right[item.right_indices[0]].path)
                for item in alignments
            ],
            [("p0", "p0"), ("p1", "p1"), ("p2", "p2")],
        )
        replacement = next(item for item in alignments if item.relation == "modify")
        self.assertEqual(left[replacement.left_indices[0]].path, f"p{changed}")
        self.assertGreaterEqual(replacement.confidence, 0.88)
        return replacement

    def test_replace_first_repeated_occurrence(self) -> None:
        replacement = self._assert_repeated_replacement(0)
        self.assertEqual(replacement.reason, "structural_replacement")

    def test_replace_middle_repeated_occurrence(self) -> None:
        replacement = self._assert_repeated_replacement(1)
        self.assertEqual(replacement.reason, "structural_replacement")

    def test_replace_last_repeated_occurrence(self) -> None:
        self._assert_repeated_replacement(2)

    def test_nonlocal_path_collision_is_not_merged(self) -> None:
        left = [self._block("p0", "OLD"), self._block("p1", "ANCHOR")]
        right = [self._block("p0", "NEW"), self._block("p1", "ANCHOR")]
        proposed = [
            Alignment((), (0,), "add", 0.9, "sequence_gap", "segment-0"),
            Alignment((1,), (1,), "same", 1.0, "exact_sequence", "segment-1"),
            Alignment((0,), (), "delete", 0.9, "sequence_gap", "segment-2"),
        ]

        result = _consolidate_structural_replacements(proposed, left, right)

        self.assertEqual(result, proposed)


if __name__ == "__main__":
    unittest.main()
