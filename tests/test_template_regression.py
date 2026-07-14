from __future__ import annotations

import hashlib
import tempfile
import unittest
from collections import Counter
from pathlib import Path

from qa.template_regression import generate_corpus, locate_template, run_corpus
from word_diff_tool.docx_parser import DocxParser


def _digest(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


class TemplateRegressionTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.template = locate_template()

    def test_real_template_parses_without_mutation(self) -> None:
        before = _digest(self.template)
        parsed = DocxParser().parse(self.template)
        counts = Counter(block.kind for block in parsed.blocks)

        self.assertGreaterEqual(len(parsed.blocks), 100)
        self.assertGreater(counts["table_cell"], 0)
        self.assertGreater(counts["paragraph"], 0)
        self.assertEqual(before, _digest(self.template))

    def test_generated_corpus_is_byte_deterministic(self) -> None:
        with tempfile.TemporaryDirectory() as first, tempfile.TemporaryDirectory() as second:
            first_cases = generate_corpus(self.template, Path(first))
            second_cases = generate_corpus(self.template, Path(second))
            first_hashes = [(_digest(case.left_path), _digest(case.right_path)) for case in first_cases]
            second_hashes = [(_digest(case.left_path), _digest(case.right_path)) for case in second_cases]

        self.assertEqual(first_hashes, second_hashes)

    def test_precision_and_recall_are_100_percent(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            report = run_corpus(self.template, Path(folder))

        print(report.summary())
        self.assertTrue(report.passed, report.diagnostics())


if __name__ == "__main__":
    unittest.main()
