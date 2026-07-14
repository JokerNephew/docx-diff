from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

from langchain_core.tools import StructuredTool

from word_diff_tool.matcher import _review_window_if_needed
from word_diff_tool.models import Alignment, DocumentBlock
from word_diff_tool.tool import create_compare_word_documents_tool


def _block(block_id: str, text: str, order: int) -> DocumentBlock:
    return DocumentBlock(
        block_id=block_id,
        path=f"document/body[1]/p[{order + 1}]",
        part="document",
        kind="paragraph",
        text=text,
        normalized=text,
        compact=text,
        order=order,
    )


class DeepAgentsToolTests(unittest.TestCase):
    @patch("word_diff_tool.tool.WordDiffEngine")
    def test_no_model_schema_defaults_and_option_forwarding(self, engine_type: Mock) -> None:
        engine = engine_type.return_value
        engine.compare.return_value = {"ok": True}
        absolute_right = str(Path.cwd() / "right.docx")

        with tempfile.TemporaryDirectory() as output_dir:
            tool = create_compare_word_documents_tool(
                None,
                default_output_dir=output_dir,
                renderer="libreoffice",
                render_dpi=240,
            )
            result = tool.invoke(
                {
                    "left_path": "relative/left.docx",
                    "right_path": absolute_right,
                    "include_same": True,
                    "use_ocr": True,
                    "ocr_languages": "chi_sim+eng",
                }
            )

        self.assertIsInstance(tool, StructuredTool)
        self.assertEqual(tool.name, "compare_word_documents")
        schema = tool.args_schema.model_json_schema()
        self.assertEqual(
            set(schema["properties"]),
            {
                "left_path",
                "right_path",
                "output_dir",
                "use_llm",
                "include_same",
                "use_ocr",
                "ocr_languages",
            },
        )
        self.assertEqual(set(schema["required"]), {"left_path", "right_path"})
        self.assertFalse(schema["properties"]["use_llm"]["default"])
        self.assertEqual(result, {"ok": True})
        engine_type.assert_called_once_with(reviewer=None)

        args, kwargs = engine.compare.call_args
        self.assertEqual(args, ("relative/left.docx", absolute_right))
        options = kwargs["options"]
        self.assertEqual(options.output_dir, output_dir)
        self.assertEqual(options.renderer, "libreoffice")
        self.assertEqual(options.render_dpi, 240)
        self.assertTrue(options.include_same)
        self.assertFalse(options.use_llm)
        self.assertTrue(options.ocr_enabled)
        self.assertEqual(options.ocr_languages, "chi_sim+eng")

    @patch("word_diff_tool.tool.WordDiffEngine")
    @patch("word_diff_tool.tool.LangChainSemanticReviewer")
    def test_model_enables_llm_by_default_and_explicit_false_disables_it(
        self,
        reviewer_type: Mock,
        engine_type: Mock,
    ) -> None:
        reviewer = reviewer_type.return_value
        engine = engine_type.return_value
        engine.compare.return_value = {"ok": True}
        model = object()

        tool = create_compare_word_documents_tool(model)
        self.assertTrue(tool.args_schema.model_json_schema()["properties"]["use_llm"]["default"])
        reviewer_type.assert_called_once_with(model)
        engine_type.assert_called_once_with(reviewer=reviewer)

        tool.invoke({"left_path": "left.docx", "right_path": "right.docx"})
        first_options = engine.compare.call_args.kwargs["options"]
        self.assertTrue(first_options.use_llm)

        tool.invoke(
            {"left_path": "left.docx", "right_path": "right.docx", "use_llm": False}
        )
        second_options = engine.compare.call_args.kwargs["options"]
        self.assertFalse(second_options.use_llm)


class MatcherReviewerFallbackTests(unittest.TestCase):
    def setUp(self) -> None:
        self.left = [_block("left-0", "alpha", 0), _block("left-1", "beta", 1)]
        self.right = [_block("right-0", "ALPHA", 0), _block("right-1", "BETA", 1)]
        self.proposed = [
            Alignment((0,), (), "delete", 0.9, "deterministic", "segment-test"),
            Alignment((1,), (), "delete", 0.9, "deterministic", "segment-test"),
            Alignment((), (0,), "add", 0.9, "deterministic", "segment-test"),
            Alignment((), (1,), "add", 0.9, "deterministic", "segment-test"),
        ]

    def _review(self, reviewer: Mock) -> list[Alignment]:
        return _review_window_if_needed(
            reviewer,
            self.left,
            self.right,
            self.proposed,
            left_offset=0,
            right_offset=0,
            segment_id="segment-test",
        )

    def test_timeout_returns_the_exact_deterministic_proposal(self) -> None:
        reviewer = Mock()
        reviewer.resolve_window.side_effect = TimeoutError("model timeout")

        self.assertIs(self._review(reviewer), self.proposed)

    def test_malformed_resolutions_return_the_exact_deterministic_proposal(self) -> None:
        malformed_groups = {
            "unknown id": [
                {"left_ids": ["unknown"], "right_ids": ["right-0"], "relation": "modify"}
            ],
            "duplicate id": [
                {
                    "left_ids": ["left-0", "left-0"],
                    "right_ids": ["right-0"],
                    "relation": "modify",
                }
            ],
            "overlapping groups": [
                {"left_ids": ["left-0"], "right_ids": ["right-0"], "relation": "modify"},
                {"left_ids": ["left-0"], "right_ids": ["right-1"], "relation": "modify"},
            ],
            "nan confidence": [
                {
                    "left_ids": ["left-0"],
                    "right_ids": ["right-0"],
                    "relation": "modify",
                    "confidence": float("nan"),
                }
            ],
            "non-numeric confidence": [
                {
                    "left_ids": ["left-0"],
                    "right_ids": ["right-0"],
                    "relation": "modify",
                    "confidence": "high",
                }
            ],
            "negative confidence": [
                {
                    "left_ids": ["left-0"],
                    "right_ids": ["right-0"],
                    "relation": "modify",
                    "confidence": -0.01,
                }
            ],
            "confidence above one": [
                {
                    "left_ids": ["left-0"],
                    "right_ids": ["right-0"],
                    "relation": "modify",
                    "confidence": 1.01,
                }
            ],
            "illegal relation": [
                {"left_ids": ["left-0"], "right_ids": ["right-0"], "relation": "delete"}
            ],
        }

        for label, groups in malformed_groups.items():
            with self.subTest(label=label):
                reviewer = Mock()
                reviewer.resolve_window.return_value = {"groups": groups}
                self.assertIs(self._review(reviewer), self.proposed)

    def test_valid_partial_resolution_is_marked_as_llm_reviewed(self) -> None:
        reviewer = Mock()
        reviewer.resolve_window.return_value = {
            "groups": [
                {
                    "left_ids": ["left-0"],
                    "right_ids": ["right-0"],
                    "relation": "modify",
                    "confidence": 0.91,
                }
            ]
        }

        reviewed = self._review(reviewer)

        self.assertIsNot(reviewed, self.proposed)
        self.assertTrue(all(item.reviewed_by_llm for item in reviewed))
        paired = next(item for item in reviewed if item.left_indices and item.right_indices)
        self.assertEqual((paired.left_indices, paired.right_indices), ((0,), (0,)))
        self.assertEqual(paired.relation, "modify")
        self.assertEqual(paired.confidence, 0.91)


if __name__ == "__main__":
    unittest.main()
