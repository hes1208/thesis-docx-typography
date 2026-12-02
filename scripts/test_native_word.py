"""Regression tests for paragraph styles, heading numbers and caption migration."""

from base64 import b64decode
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
import subprocess
import sys
import unittest

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt

from native_word import LABELS, UNINDENTED_STYLE, elem, list_bindings, number_id, numbering, seq_label


SCRIPT = Path(__file__).with_name("apply_typography.py")


def fixture(path, duplicate=False):
    doc = Document()
    doc.styles["Normal"].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    doc.styles["Heading 2"].element.get_or_add_pPr().get_or_add_ind().set(qn("w:hangingChars"), "200")
    doc.add_paragraph("Thesis", style="Title")
    for text in ("1. 研究内容", "1.1 研究背景", "1.1.1 研究对象", "2. 方法", "2.1 样本来源"):
        p = doc.add_paragraph(text)
        p.runs[0].font.size = Pt(22)
    p = doc.add_paragraph("见表7和图9。")
    # An unrelated field in the same paragraph must survive text replacement.
    r = p.add_run()._r
    r.append(elem("fldChar", fldCharType="begin"))
    r = p.add_run()._r
    ic = elem("instrText")
    ic.text = " ADDIN EN.CITE TEST "
    r.append(ic)
    p.add_run()._r.append(elem("fldChar", fldCharType="separate"))
    p.add_run("(Author, 2026)")
    p.add_run()._r.append(elem("fldChar", fldCharType="end"))
    doc.add_table(rows=1, cols=1).cell(0, 0).text = "first"
    doc.add_paragraph("表7：甲")
    doc.add_paragraph(f"表{7 if duplicate else 3}｜乙")
    doc.add_table(rows=1, cols=1).cell(0, 0).text = "second"
    doc.add_paragraph("图9 示意图")
    png = b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==")
    doc.add_picture(BytesIO(png), width=Pt(25))
    doc.save(path)


class NativeWordTests(unittest.TestCase):
    def execute(self, *args):
        return subprocess.run([sys.executable, "-X", "utf8", "-B", str(SCRIPT), *map(str, args)],
                              capture_output=True, text=True, encoding="utf-8")

    def test_modes_position_order_and_live_fields(self):
        with TemporaryDirectory() as folder:
            base = Path(folder)
            input_path = base / "source.docx"
            fixture(input_path)
            for mode, labels in LABELS.items():
                with self.subTest(mode=mode):
                    output = base / f"{mode}.docx"
                    result = self.execute(input_path, "--caption-mode", mode, "--output", output)
                    self.assertEqual(result.returncode, 0, result.stderr)
                    doc = Document(output)
                    caps = [p for p in doc.paragraphs if p.style.name == "Caption"]
                    gap = "" if mode.startswith("zh") else " "
                    separator = " " if mode.startswith("zh") else " | "
                    self.assertEqual([p.text for p in caps],
                                     [f"{labels['table']}{gap}1{separator}甲", f"{labels['table']}{gap}2{separator}乙",
                                      f"{labels['figure']}{gap}1{separator}示意图"])
                    self.assertEqual([seq_label(p) for p in caps], [labels["table"]] * 2 + [labels["figure"]])
                    self.assertTrue(all(p._p.getnext().tag == qn("w:tbl") for p in caps[:2]))
                    self.assertTrue(caps[2]._p.getprevious().xpath("./w:r/w:drawing"))
                    self.assertTrue(caps[0].paragraph_format.keep_with_next)
                    body = doc.paragraphs[6]
                    self.assertIn(f"见{labels['table']}{gap}1和{labels['figure']}{gap}1。", body.text)
                    self.assertEqual([n.text for n in body._p.iter(qn("w:instrText"))], [" ADDIN EN.CITE TEST "])
                    self.assertEqual(body._p.pPr.ind.get(qn("w:firstLineChars")), "200")
                    self.assertEqual(doc.tables[0].cell(0, 0).paragraphs[0]._p.pPr.ind.get(qn("w:firstLineChars")), "0")
                    for name in ("Title", "Heading 1", "Heading 2", "Heading 3", "Caption"):
                        style = doc.styles[name]
                        self.assertEqual(style.base_style.name, UNINDENTED_STYLE)
                        self.assertIsNone(style.base_style.base_style)
                        self.assertEqual(style.next_paragraph_style.name, "Normal")
                        ind = style.element.pPr.ind
                        self.assertEqual(ind.get(qn("w:firstLine")), "0")
                        self.assertEqual(ind.get(qn("w:firstLineChars")), "0")
                        self.assertIsNone(ind.get(qn("w:hangingChars")))
                    self.assertEqual(doc.styles["Heading 2"].paragraph_format.alignment, WD_ALIGN_PARAGRAPH.JUSTIFY)
                    abstract, instance = list_bindings(numbering(doc))
                    self.assertIsNotNone(abstract)
                    for p, level in zip(doc.paragraphs[1:6], (1, 2, 3, 1, 2)):
                        self.assertEqual(p.style.name, f"Heading {level}")
                        self.assertIsNone(p.runs[-1].font.size)
                        self.assertIsNone(p._p.pPr.ind)
                        self.assertEqual(number_id(p.style.element.pPr), instance.numId)

                    # Reformat a previously generated native caption. A pipe in
                    # its title is content. Only the separator after SEQ may change.
                    caps[0].add_run(" | 内容")
                    expected = [p.text for p in doc.paragraphs]
                    instructions = [node.text for node in doc.element.xpath(".//w:instrText")]
                    previous = base / f"{mode}-previous.docx"
                    wrong = (" | ", "", ": ") if mode.startswith("zh") else (" ", "", "\t")
                    for p, old_separator in zip(caps, wrong):
                        next(run for run in p.runs if run.text == separator).text = old_separator
                    doc.save(previous)
                    again = base / f"{mode}-again.docx"
                    result = self.execute(previous, "--output", again)
                    self.assertEqual(result.returncode, 0, result.stderr)
                    repeated = Document(again)
                    self.assertEqual([p.text for p in repeated.paragraphs], expected)
                    self.assertEqual([node.text for node in repeated.element.xpath(".//w:instrText")], instructions)
                    self.assertEqual(len(instructions), 4)

    def test_duplicate_caption_aborts_before_output(self):
        with TemporaryDirectory() as folder:
            source, output = [Path(folder) / name for name in ("source.docx", "output.docx")]
            fixture(source, duplicate=True)
            result = self.execute(source, "--output", output)
            self.assertNotEqual(result.returncode, 0)
            self.assertIn("Duplicate caption", result.stderr)
            self.assertFalse(output.exists())


if __name__ == "__main__":
    unittest.main()

