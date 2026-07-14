from __future__ import annotations

import tempfile
import unittest
import zipfile
from pathlib import Path

from word_diff_tool.docx_parser import DocxParser


DOCUMENT_START = """\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document
    xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
    xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
    xmlns:v="urn:schemas-microsoft-com:vml">
  <w:body>
"""
DOCUMENT_END = """\
  </w:body>
</w:document>
"""


def _write_docx(folder: str, body_xml: str) -> Path:
    """Create the smallest ZIP package accepted by the parser."""
    path = Path(folder, "synthetic.docx")
    document_xml = f"{DOCUMENT_START}{body_xml}{DOCUMENT_END}"
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("word/document.xml", document_xml)
    return path


class DocxParserBoundaryTests(unittest.TestCase):
    def _parse(self, body_xml: str):
        with tempfile.TemporaryDirectory() as folder:
            return DocxParser().parse(_write_docx(folder, body_xml))

    def test_alternate_content_uses_one_nonempty_choice_or_fallback(self) -> None:
        parsed = self._parse(
            """
            <w:p>
              <w:r><w:t>before-</w:t></w:r>
              <mc:AlternateContent>
                <mc:Choice Requires="wps"><w:r><w:t>choice</w:t></w:r></mc:Choice>
                <mc:Fallback><w:r><w:t>fallback</w:t></w:r></mc:Fallback>
              </mc:AlternateContent>
              <w:r><w:t>-after</w:t></w:r>
            </w:p>
            <w:p>
              <mc:AlternateContent>
                <mc:Choice Requires="wps"/>
                <mc:Fallback><w:r><w:t>fallback-only</w:t></w:r></mc:Fallback>
              </mc:AlternateContent>
            </w:p>
            """
        )

        self.assertEqual([block.text for block in parsed.blocks], ["before-choice-after", "fallback-only"])

    def test_alternate_content_emits_duplicate_text_box_only_once(self) -> None:
        parsed = self._parse(
            """
            <w:p>
              <w:r><w:t>body</w:t></w:r>
              <mc:AlternateContent>
                <mc:Choice Requires="wps">
                  <w:drawing><wps:wsp><wps:txbx><w:txbxContent>
                    <w:p><w:r><w:t>box-value</w:t></w:r></w:p>
                  </w:txbxContent></wps:txbx></wps:wsp></w:drawing>
                </mc:Choice>
                <mc:Fallback>
                  <w:pict><v:shape><v:textbox><w:txbxContent>
                    <w:p><w:r><w:t>box-value</w:t></w:r></w:p>
                  </w:txbxContent></v:textbox></v:shape></w:pict>
                </mc:Fallback>
              </mc:AlternateContent>
            </w:p>
            """
        )

        self.assertEqual([(block.kind, block.text) for block in parsed.blocks], [
            ("paragraph", "body"),
            ("text_box", "box-value"),
        ])

    def test_table_rows_cells_and_paragraphs_inside_visible_wrappers(self) -> None:
        parsed = self._parse(
            """
            <w:tbl>
              <w:sdt><w:sdtContent><w:tr>
                <w:sdt><w:sdtContent><w:tc>
                  <w:ins><w:p><w:r><w:t>inserted</w:t></w:r></w:p></w:ins>
                  <w:del><w:p><w:r><w:t>deleted</w:t></w:r></w:p></w:del>
                  <w:moveFrom><w:p><w:r><w:t>moved-out</w:t></w:r></w:p></w:moveFrom>
                  <w:moveTo><w:p><w:r><w:t>moved-in</w:t></w:r></w:p></w:moveTo>
                  <w:tbl><w:tr><w:tc>
                    <w:p><w:r><w:t>nested</w:t></w:r></w:p>
                  </w:tc></w:tr></w:tbl>
                </w:tc></w:sdtContent></w:sdt>
              </w:tr></w:sdtContent></w:sdt>
              <w:ins><w:tr><w:tc>
                <w:p><w:r><w:t>second-row</w:t></w:r></w:p>
              </w:tc></w:tr></w:ins>
            </w:tbl>
            """
        )

        self.assertEqual([block.text for block in parsed.blocks], [
            "inserted",
            "moved-in",
            "nested",
            "second-row",
        ])
        self.assertTrue(all(block.kind == "table_cell" for block in parsed.blocks))
        self.assertEqual(
            [(block.text, block.metadata["row"], block.metadata["cell"]) for block in parsed.blocks if block.text != "nested"],
            [("inserted", 0, 0), ("moved-in", 0, 0), ("second-row", 1, 0)],
        )

    def test_word_special_characters_have_deterministic_text(self) -> None:
        parsed = self._parse(
            """
            <w:p><w:r>
              <w:t>A</w:t><w:noBreakHyphen/><w:t>B</w:t><w:softHyphen/>
              <w:t>C</w:t><w:sym w:font="Wingdings" w:char="F0A7"/><w:t>D</w:t>
            </w:r></w:p>
            """
        )

        self.assertEqual([block.text for block in parsed.blocks], ["A\u2011B\u00adC\uf0a7D"])


if __name__ == "__main__":
    unittest.main()
