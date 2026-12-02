"""Exercise the layout in desktop Word after saving and reopening a scratch copy."""

from pathlib import Path
from tempfile import TemporaryDirectory
import subprocess
import sys

from docx import Document
from docx.oxml.ns import qn

from native_word import list_bindings, numbering
from test_native_word import fixture


HEADINGS = (-2, -3, -4)
TITLE = -63
CAPTION = -35


def assert_indent(fmt, expected):
    assert fmt.CharacterUnitFirstLineIndent == expected, fmt.CharacterUnitFirstLineIndent
    if expected == 0:
        assert fmt.FirstLineIndent == 0, fmt.FirstLineIndent


def verify_paragraphs(doc, expected_numbers):
    names = {doc.Styles(i).NameLocal: i for i in (TITLE, *HEADINGS, CAPTION)}
    for i in names.values():
        assert_indent(doc.Styles(i).ParagraphFormat, 0)
    numbers, title_count = [], 0
    for paragraph in doc.Paragraphs:
        r = paragraph.Range
        style = r.Style
        kind = names.get(style.NameLocal) if style is not None else None
        if kind is None:
            continue
        assert_indent(r.ParagraphFormat, 0)
        if kind == TITLE:
            title_count += 1
        if kind in HEADINGS:
            numbers.append(r.ListFormat.ListString)
    assert title_count == 1
    assert numbers == expected_numbers, numbers


def verify_captions(doc, expected):
    fields = []
    for field in doc.Fields:
        if field.Code.Text.lstrip().startswith("SEQ "):
            assert field.Update()
            fields.append(field.Result.Paragraphs(1).Range.Text.rstrip("\r"))
    assert fields == expected, fields


def add_headings(doc, expected_numbers, before):
    text = "测试新增标题"
    for i, expected in zip((TITLE, *HEADINGS), ("", *expected_numbers)):
        doc.Range(before, before).InsertBefore(text + "\r")
        paragraph = doc.Range(before, before + len(text)).Paragraphs(1)
        before += len(text) + 1
        paragraph.Range.Style = doc.Styles(i)
        assert_indent(paragraph.Range.ParagraphFormat, 0)
        actual = paragraph.Range.ListFormat.ListString
        assert actual == expected, (i, actual, expected, paragraph.Range.Text)


def verify_fixture(app, path, saved, numbers, captions, caption_labels):
    doc = app.Documents.Open(str(path), False, True, False)
    try:
        assert doc.ReadOnly
        verify_paragraphs(doc, numbers)
        verify_captions(doc, captions)
        doc.SaveAs2(str(saved), 16)
    finally:
        doc.Close(0)
    doc = app.Documents.Open(str(saved), False, True, False)
    try:
        verify_paragraphs(doc, numbers)
        verify_captions(doc, captions)
        for label, count in caption_labels:
            assert len(doc.GetCrossReferenceItems(label)) == count
        for paragraph in doc.Paragraphs:
            if paragraph.Range.Text.startswith("见"):
                assert_indent(paragraph.Range.ParagraphFormat, 2)
                body_start = paragraph.Range.Start
                break
        else:
            raise AssertionError("Body paragraph not found")
        add_headings(doc, ("3.", "3.1", "3.1.1"), before=body_start)
    finally:
        doc.Close(0)


def main():
    from win32com.client import DispatchEx

    cli = Path(__file__).with_name("apply_typography.py")
    cases = {
        "zh-main": (["表1 甲", "表2 乙", "图1 示意图"], [("表", 2), ("图", 1)]),
        "en-main": (["Table 1 | 甲", "Table 2 | 乙", "Figure 1 | 示意图"], [("Table", 2), ("Figure", 1)]),
    }
    numbers = ["1.", "1.1", "1.1.1", "2.", "2.1"]
    with TemporaryDirectory(prefix="thesis-word-") as folder:
        base = Path(folder)
        source = base / "source.docx"
        fixture(source)
        app = DispatchEx("Word.Application")
        if app.Documents.Count:
            raise RuntimeError("Expected an isolated Word instance without documents")
        app.DisplayAlerts = 0
        app.AutomationSecurity = 3
        try:
            for mode, (captions, caption_labels) in cases.items():
                path = base / f"{mode}.docx"
                subprocess.run([sys.executable, "-B", "-X", "utf8", str(cli), str(source), "--preset", "2",
                                "--caption-mode", mode, "--output", str(path), "--quiet"], check=True)
                # Simulate the three heading styles losing their own explicit zero.
                # The inherited base must still provide zero rather than Normal's two characters.
                doc = Document(path)
                for depth in (1, 2, 3):
                    ppr = doc.styles[f"Heading {depth}"].element.pPr
                    ppr.remove(ppr.ind)
                abstract, _ = list_bindings(numbering(doc))
                for level in abstract.findall(qn("w:lvl")):
                    ppr = level.find(qn("w:pPr"))
                    ppr.remove(ppr.find(qn("w:ind")))
                doc.save(path)
                verify_fixture(app, path, base / f"{mode}-saved.docx", numbers, captions, caption_labels)
                print(f"{mode}: verified in Word after saving and reopening, including newly applied heading styles")
        finally:
            app.Quit(0)


if __name__ == "__main__":
    main()

