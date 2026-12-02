"""Regression tests for the preset engine: styles, numbering, captions, tables.

Fixtures are generated at run time from a minimal DOCX, so the repository never
ships a real manuscript.
"""

from base64 import b64decode
from io import BytesIO
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "apply_typography.py"
sys.path.insert(0, str(ROOT / "scripts"))

import apply_typography as at  # noqa: E402
import native_word as nw  # noqa: E402

PNG = b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg=="
)


def run_script(*args):
    return subprocess.run(
        [sys.executable, "-X", "utf8", "-B", str(SCRIPT), *map(str, args)],
        capture_output=True, text=True, encoding="utf-8",
    )


def build(path, second_heading="1.1 概念界定", two_row_header=False):
    """A compliant manuscript: title, 1/1.1/1.1.1 headings, one table, one figure."""
    doc = Document()
    doc.add_paragraph("人工智能赋能水稻种植", style="Title")
    doc.add_paragraph("1. 引言")
    doc.add_paragraph(second_heading)
    doc.add_paragraph("1.1.1 符号人工智能")
    doc.add_paragraph("结果见表1 和图1 的汇总，正文段落用于核对首行缩进。")
    doc.add_paragraph("表1 排放因子")

    if two_row_header:
        table = doc.add_table(rows=4, cols=3)
        head = table.rows[0]
        head.cells[0].merge(head.cells[1]).text = "分组一"
        head.cells[2].text = "分组二"
        for index, name in enumerate(("一级", "二级", "三级")):
            table.rows[1].cells[index].text = name
        for row in (2, 3):
            for column in range(3):
                table.rows[row].cells[column].text = f"值{row}{column}"
    else:
        table = doc.add_table(rows=3, cols=3)
        for column, name in enumerate(("物种", "面积", "因子")):
            table.rows[0].cells[column].text = name
        for row in (1, 2):
            for column in range(3):
                table.rows[row].cells[column].text = f"值{row}{column}"

    picture = doc.add_paragraph()
    picture.add_run().add_picture(BytesIO(PNG), width=Pt(20))
    doc.add_paragraph("图1 研究框架")
    doc.save(path)


def cell_borders(cell):
    """Edge name -> (w:val, w:sz) for one table cell."""
    tc_pr = cell._tc.tcPr
    found = {}
    if tc_pr is None:
        return found
    borders = tc_pr.find(qn("w:tcBorders"))
    if borders is None:
        return found
    for child in borders:
        found[child.tag.split("}")[1]] = (child.get(qn("w:val")), child.get(qn("w:sz")))
    return found


class PresetTests(unittest.TestCase):
    def test_size_ladder_and_reference_step(self):
        first, second = at.preset(1), at.preset(2)
        self.assertEqual([first[r].size for r in ("title", "heading1", "heading2", "heading3", "body")],
                         [16.0, 15.0, 14.0, 12.0, 12.0])
        self.assertEqual([second[r].size for r in ("title", "heading1", "heading2", "heading3", "body")],
                         [15.0, 14.0, 12.0, 10.5, 10.5])
        # References are derived from the body size, not hard-coded per preset.
        self.assertEqual(first["references"].size, 10.5)
        self.assertEqual(second["references"].size, 9.0)
        self.assertEqual(first["body"].line, 1.5)
        self.assertEqual(second["body"].line, 1.2)

    def test_caption_and_heading_weights(self):
        for number in (1, 2):
            formats = at.preset(number)
            self.assertTrue(formats["caption"].center)
            self.assertTrue(formats["caption"].bold)
            self.assertFalse(formats["heading1"].bold)
            self.assertEqual(formats["body"].indent_chars, 2)
            self.assertEqual(formats["heading1"].space_after, 4)


class EndToEndTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.base = Path(self._tmp.name)
        self.source = self.base / "source.docx"

    def tearDown(self):
        self._tmp.cleanup()

    def _apply(self, *extra, name="output.docx", source=None):
        output = self.base / name
        result = run_script(source or self.source, "--preset", "2", "--output", output, *extra)
        self.assertEqual(result.returncode, 0, result.stderr)
        return output, Document(str(output))

    def test_preview_writes_nothing(self):
        build(self.source)
        before = self.source.stat().st_mtime_ns
        result = run_script(self.source, "--preset", "2")
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn("preview only", result.stdout)
        self.assertEqual(self.source.stat().st_mtime_ns, before)
        self.assertFalse((self.base / "output.docx").exists())

    def test_output_is_created_once(self):
        build(self.source)
        output, _ = self._apply()
        self.assertTrue(output.exists())
        again = run_script(self.source, "--preset", "2", "--output", output)
        self.assertNotEqual(again.returncode, 0)
        self.assertIn("already exists", again.stderr)

    def test_styles_numbering_and_captions(self):
        build(self.source)
        _, doc = self._apply()
        paragraphs = doc.paragraphs
        self.assertEqual(paragraphs[0].style.name, "Title")
        # The hand-typed prefix moves into the Word list; text keeps the title.
        self.assertEqual([p.style.name for p in paragraphs[1:4]], ["Heading 1", "Heading 2", "Heading 3"])
        self.assertEqual([p.text for p in paragraphs[1:4]], ["引言", "概念界定", "符号人工智能"])
        bound = {nw.number_id(doc.styles[f"Heading {level}"].element.pPr) for level in (1, 2, 3)}
        self.assertEqual(len(bound), 1)
        self.assertIsNotNone(bound.pop())

        body = paragraphs[4]
        self.assertEqual(body._p.pPr.ind.get(qn("w:firstLineChars")), "200")
        self.assertEqual(body.style.name, "Normal")

        caption = paragraphs[5]
        self.assertEqual(caption.style.name, "Caption")
        self.assertEqual(caption.text, "表1 排放因子")
        self.assertTrue(caption.paragraph_format.keep_with_next)
        self.assertEqual(caption._p.getnext().tag, qn("w:tbl"))
        self.assertEqual(nw.seq_label(caption), "表")

    def test_three_line_table(self):
        build(self.source)
        _, doc = self._apply()
        table = doc.tables[0]
        self.assertEqual(cell_borders(table.rows[0].cells[0])["top"], ("single", "8"))
        self.assertEqual(cell_borders(table.rows[0].cells[0])["bottom"], ("single", "4"))
        self.assertEqual(cell_borders(table.rows[0].cells[0])["left"], ("nil", None))
        self.assertEqual(cell_borders(table.rows[-1].cells[0])["bottom"], ("single", "8"))
        self.assertEqual(cell_borders(table.rows[1].cells[0])["top"], ("nil", None))
        self.assertEqual(cell_borders(table.rows[1].cells[0])["bottom"], ("nil", None))

    def test_two_row_header_rule_lands_under_second_row(self):
        build(self.source, two_row_header=True)
        _, doc = self._apply("--header-rows", "2")
        table = doc.tables[0]
        self.assertEqual(cell_borders(table.rows[0].cells[0])["top"], ("single", "8"))
        self.assertEqual(cell_borders(table.rows[0].cells[0])["bottom"], ("nil", None))
        self.assertEqual(cell_borders(table.rows[1].cells[0])["bottom"], ("single", "4"))
        self.assertEqual(cell_borders(table.rows[2].cells[0])["top"], ("nil", None))

    def test_english_caption_separator(self):
        build(self.source)
        _, doc = self._apply("--caption-mode", "en-main")
        captions = [p for p in doc.paragraphs if p.style.name == "Caption"]
        self.assertEqual([p.text for p in captions], ["Table 1 | 排放因子", "Figure 1 | 研究框架"])

    def test_heading_number_mismatch_is_rejected(self):
        build(self.source, second_heading="1.2 概念界定")
        output = self.base / "output.docx"
        result = run_script(self.source, "--preset", "2", "--output", output)
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("does not match", result.stderr)
        self.assertFalse(output.exists())

    def test_duplicate_caption_is_rejected(self):
        build(self.source)
        doc = Document(str(self.source))
        doc.add_paragraph("表1 重复的题注")
        doc.add_table(rows=1, cols=1).cell(0, 0).text = "额外表格"
        doc.save(str(self.source))
        output = self.base / "output.docx"
        result = run_script(self.source, "--preset", "2", "--output", output)
        self.assertNotEqual(result.returncode, 0)
        self.assertFalse(output.exists())


if __name__ == "__main__":
    unittest.main()
