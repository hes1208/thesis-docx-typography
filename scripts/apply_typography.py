"""Apply a fixed Chinese thesis typography preset to a Word document.

Two presets ship with the skill (see references/presets.md). The default run is a
preview: it classifies every paragraph, reports what would change, and writes
nothing until --output is given. Existing files are never overwritten.
"""
from __future__ import annotations

import argparse
from collections import Counter
import json
import re
import sys
from io import BytesIO
from dataclasses import dataclass, replace
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.run import Run

from native_word import (
    LABELS, STYLES, UNINDENTED_STYLE, bind_captions, bind_heading_styles, bind_headings,
    caption_match, list_bindings, number_id, numbering, outline_role,
    seq_label, set_first_line_indent, set_style, update_references, use_style,
)

# Chinese point sizes used by the presets.
SIZES = {"三号": 16.0, "小三": 15.0, "四号": 14.0, "小四": 12.0, "五号": 10.5, "小五": 9.0}
# Descending ladder, so "one size smaller than the body" is derived, not hard-coded.
LADDER = [16.0, 15.0, 14.0, 12.0, 10.5, 9.0, 7.5]


def one_size_down(size: float) -> float:
    """Next smaller size on the Chinese point ladder."""
    for candidate in LADDER:
        if candidate < size - 0.01:
            return candidate
    return LADDER[-1]


@dataclass(frozen=True)
class RoleFormat:
    size: float           # latin and CJK point size
    cjk: str              # East Asian font
    bold: bool            # True forces bold, False forces regular
    bold_keep: bool = False   # True leaves each run's existing bold untouched
    indent_chars: int = 0     # first-line indent in characters (0 = none)
    space_before: float = 0.0
    space_after: float = 0.0
    line: float = 1.0         # multiple line spacing
    center: bool = False


def preset(number: int) -> dict[str, RoleFormat]:
    """Return the role formats for preset 1 or 2."""
    if number == 1:
        line = 1.5
        body = SIZES["小四"]
        return {
            "title":      RoleFormat(SIZES["三号"], "黑体", False, indent_chars=0, space_after=4, line=line),
            "heading1":   RoleFormat(SIZES["小三"], "黑体", False, indent_chars=0, space_after=4, line=line),
            "heading2":   RoleFormat(SIZES["四号"], "黑体", False, indent_chars=0, space_after=4, line=line),
            "heading3":   RoleFormat(SIZES["小四"], "黑体", False, indent_chars=0, space_after=4, line=line),
            "body":       RoleFormat(body, "宋体", False, bold_keep=True, indent_chars=2, line=line),
            "caption":    RoleFormat(SIZES["五号"], "宋体", True, indent_chars=0, line=1.0, center=True),
            "table_text": RoleFormat(SIZES["五号"], "宋体", False, bold_keep=True, indent_chars=0, line=1.0),
            "table_note": RoleFormat(SIZES["五号"], "宋体", False, indent_chars=0, line=1.0),
            # Reference list runs one step below the body size (rule, not a fixed number).
            "references": RoleFormat(one_size_down(body), "宋体", False, indent_chars=0, line=line),
        }
    if number == 2:
        line = 1.2
        body = SIZES["五号"]
        return {
            "title":      RoleFormat(SIZES["小三"], "黑体", False, indent_chars=0, space_after=4, line=line),
            "heading1":   RoleFormat(SIZES["四号"], "黑体", False, indent_chars=0, space_after=4, line=line),
            "heading2":   RoleFormat(SIZES["小四"], "黑体", False, indent_chars=0, space_after=4, line=line),
            "heading3":   RoleFormat(SIZES["五号"], "黑体", False, indent_chars=0, space_after=4, line=line),
            "body":       RoleFormat(body, "宋体", False, bold_keep=True, indent_chars=2, line=line),
            "caption":    RoleFormat(SIZES["小五"], "宋体", True, indent_chars=0, line=1.0, center=True),
            "table_text": RoleFormat(SIZES["小五"], "宋体", False, bold_keep=True, indent_chars=0, line=1.0),
            "table_note": RoleFormat(SIZES["小五"], "宋体", False, indent_chars=0, line=1.0),
            "references": RoleFormat(one_size_down(body), "宋体", False, indent_chars=0, line=line),
        }
    raise ValueError(f"Unknown preset: {number}")


LATIN = "Times New Roman"

# ---- classification ------------------------------------------------------

HEADING_NUMBER = re.compile(r"^\s*(\d+(?:[.．]\d+){0,2})([.．、]?)(\s*)(\S.*)$")
CHAPTER = re.compile(r"^\s*第\s*[一二三四五六七八九十百\d]+\s*[章节篇]")
CN_LIST = re.compile(r"^\s*[一二三四五六七八九十]+\s*[、.]\s*\S")
NOTE = re.compile(r"^\s*(?:注|Note|Notes)\s*[:：]")
SENTENCE_PUNCT = re.compile(r"[。；！？]")
UNIT_AFTER_NUMBER = re.compile(r"^[倍％%‰℃个件项种条]")


def classify(paragraph, index, title_indexes, ref_styles):
    """Assign one role to a paragraph. Order matters: identity first, then form."""
    style = (paragraph.style.name or "").strip()
    text = paragraph.text.strip()
    lowered = style.lower()

    if index in title_indexes or style in ("Title", "标题") or lowered in ("title", "doc title"):
        return "title", f"style={style}"

    native_role = outline_role(paragraph)
    if native_role:
        return native_role, f"style={style}"

    if any(key in lowered for key in ref_styles):
        return "references", f"style={style}"

    if not text:
        return "empty", "no visible text"

    if NOTE.match(text) and len(text) <= 200:
        return "table_note", "note marker"

    if caption_match(paragraph) or seq_label(paragraph):
        return "caption", "caption label or Word SEQ"

    if CHAPTER.match(text) or CN_LIST.match(text):
        if len(text) <= 45 and not SENTENCE_PUNCT.search(text):
            return "heading1", "chapter label"

    match = HEADING_NUMBER.match(text)
    if match:
        number, sep, gap, rest = match.groups()
        depth = len(re.split(r"[.．]", number))
        allowed = (
            len(text) <= 45
            and not SENTENCE_PUNCT.search(text)
            and not text.startswith(("（", "("))
            and len(rest) >= 2
            and not (depth >= 2 and not gap and UNIT_AFTER_NUMBER.match(rest))
            and (depth >= 2 or sep or gap)
        )
        if allowed:
            return f"heading{min(depth, 3)}", f"numbered heading {number}"
        return "body", f"number-like prefix {number!r} rejected"

    return "body", "default"


# ---- formatting ----------------------------------------------------------

def _clear_indent(paragraph, drop_right=False):
    p_pr = paragraph._p.pPr
    if p_pr is None:
        return
    ind = p_pr.find(qn("w:ind"))
    if ind is None:
        return
    attributes = ["w:firstLine", "w:firstLineChars", "w:left", "w:leftChars",
                  "w:hanging", "w:hangingChars", "w:start", "w:startChars"]
    if drop_right:
        # A centred title with a direct right indent drifts off centre.
        attributes += ["w:right", "w:rightChars", "w:end", "w:endChars"]
    for attr in attributes:
        if ind.get(qn(attr)) is not None:
            del ind.attrib[qn(attr)]


def _format_run(run, spec: RoleFormat, size_pt=None):
    size = Pt(size_pt if size_pt is not None else spec.size)
    run.font.size = size
    run.font.name = LATIN
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = r_pr.makeelement(qn("w:rFonts"), {})
        r_pr.insert(0, r_fonts)
    for key in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        r_fonts.attrib.pop(qn("w:" + key), None)
    r_fonts.set(qn("w:ascii"), LATIN)
    r_fonts.set(qn("w:hAnsi"), LATIN)
    r_fonts.set(qn("w:eastAsia"), spec.cjk)
    r_fonts.set(qn("w:cs"), LATIN)
    if not spec.bold_keep:
        run.font.bold = spec.bold
    # Character-unit size, so Word's font dialog shows the right value. Insert
    # right after w:sz to keep the rPr child order valid.
    point = size_pt if size_pt is not None else spec.size
    sz = r_pr.find(qn("w:sz"))
    sz_cs = r_pr.find(qn("w:szCs"))
    if sz_cs is None:
        sz_cs = r_pr.makeelement(qn("w:szCs"), {})
        if sz is not None:
            sz.addnext(sz_cs)
        else:
            r_pr.append(sz_cs)
    sz_cs.set(qn("w:val"), str(int(point * 2)))


def _format_mark(paragraph, spec: RoleFormat):
    """Paragraph mark (¶) properties, so the invisible end-of-paragraph run does
    not keep the old font — it shows up in PDF text extraction and in line ends."""
    p_pr = paragraph._p.get_or_add_pPr()
    r_pr = p_pr.find(qn("w:rPr"))
    if r_pr is None:
        r_pr = OxmlElement("w:rPr")
        p_pr.insert_element_before(r_pr, "w:sectPr", "w:pPrChange")
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:ascii"), LATIN)
    r_fonts.set(qn("w:hAnsi"), LATIN)
    r_fonts.set(qn("w:eastAsia"), spec.cjk)
    r_fonts.set(qn("w:cs"), LATIN)
    for tag, value in (("w:sz", int(spec.size * 2)), ("w:szCs", int(spec.size * 2))):
        el = r_pr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            r_pr.append(el)
        el.set(qn("w:val"), str(value))
    if not spec.bold_keep:
        bold = r_pr.find(qn("w:b"))
        if spec.bold and bold is None:
            r_pr.insert(1, OxmlElement("w:b"))
        elif not spec.bold and bold is not None:
            r_pr.remove(bold)


def format_paragraph(paragraph, spec: RoleFormat):
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(spec.space_before)
    fmt.space_after = Pt(spec.space_after)
    fmt.line_spacing = spec.line
    # Block-level roles (title, headings, captions) get both side indents cleared;
    # a centred title with a direct right indent drifts off centre.
    _clear_indent(paragraph, drop_right=(spec.indent_chars == 0))
    set_first_line_indent(paragraph._p.get_or_add_pPr(), spec.indent_chars, spec.size)
    if spec.center:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in iter_runs(paragraph):
        _format_run(run, spec)
    _format_mark(paragraph, spec)


def document_alignment(doc):
    defaults = doc.styles.element.xpath("./w:docDefaults/w:pPrDefault/w:pPr/w:jc")
    return defaults[0].val if defaults else WD_ALIGN_PARAGRAPH.LEFT


def effective_alignment(paragraph, default):
    if paragraph.alignment is not None:
        return paragraph.alignment
    visited = set()
    style = paragraph.style
    while style is not None and style.style_id not in visited:
        alignment = style.paragraph_format.alignment
        if alignment is not None:
            return alignment
        visited.add(style.style_id)
        style = style.base_style
    return default


def describe_format(paragraph, inherit=False):
    sizes = {run.font.size.pt for run in iter_runs(paragraph) if run.font.size is not None}
    style = paragraph.style
    if inherit and not sizes and style.font.size is not None:
        sizes.add(style.font.size.pt)
    line = paragraph.paragraph_format.line_spacing
    if inherit and line is None:
        line = style.paragraph_format.line_spacing
    ppr = paragraph._p.pPr
    ind = ppr.find(qn("w:ind")) if ppr is not None else None
    chars = ind.get(qn("w:firstLineChars")) if ind is not None else None
    if chars is None and inherit and style.element.pPr is not None:
        ind = style.element.pPr.find(qn("w:ind"))
        chars = ind.get(qn("w:firstLineChars")) if ind is not None else None
    return {"sizes": sorted(sizes), "line": line, "indent_chars": int(chars) / 100 if chars is not None else None}


def apply_preset(doc, formats, title_indexes, ref_styles, heading_bold, overrides, caption_mode):
    """Classify once, migrate native structures, then apply the preset."""
    paragraphs = doc.paragraphs
    classified = [classify(p, i, title_indexes, ref_styles) for i, p in enumerate(paragraphs)]
    roles = [overrides.get(str(i), role) for i, (role, _) in enumerate(classified)]
    before = [describe_format(p, True) for p in paragraphs]
    default_alignment = document_alignment(doc)
    source_alignments = [effective_alignment(p, default_alignment) for p in paragraphs]
    original_xml = [p._p.xml for p in paragraphs]
    if heading_bold:
        for role in ("title", "heading1", "heading2", "heading3"):
            formats[role] = replace(formats[role], bold=True, bold_keep=False)

    remarks = {}
    style_roles = set(roles) & STYLES.keys()
    if any(role.startswith("heading") for role in style_roles):
        style_roles.update(("heading1", "heading2", "heading3"))
    styles = {role: set_style(doc, role, formats[role], LATIN) for role in STYLES if role in style_roles}
    for role, style in styles.items():
        if formats[role].center:
            continue
        original = Counter(a for a, kind in zip(source_alignments, roles) if kind == role)
        if original:
            style.paragraph_format.alignment = original.most_common(1)[0][0]
    if "heading1" in styles:
        list_id = bind_heading_styles(doc, styles)
        bind_headings(paragraphs, roles, list_id, HEADING_NUMBER, remarks)
    caption_updates = bind_captions(doc, paragraphs, roles, caption_mode, remarks)

    log = []
    saved_roles = {}
    for index, (paragraph, role) in enumerate(zip(paragraphs, roles)):
        classified_role, reason = classified[index]
        if str(index) in overrides:
            reason = f"override {classified_role} -> {role}"
        remark = remarks.get(index, "")
        if remark:
            reason += f"; {remark}"
        if role == "body" and caption_updates:
            refs = update_references(paragraph, caption_updates)
            if refs:
                reason += "; references " + ", ".join(refs)
        if not remark.startswith("review:"):
            alignment = WD_ALIGN_PARAGRAPH.CENTER if formats.get(role) and formats[role].center else source_alignments[index]
            if role in styles:
                style = styles[role]
                use_style(paragraph, style, role, list(iter_runs(paragraph)))
                if not formats[role].center:
                    paragraph.alignment = None if style.paragraph_format.alignment == alignment else alignment
            elif role != "empty":
                format_paragraph(paragraph, formats[role])
            saved_roles[paragraph._p] = (role, alignment)
        after = describe_format(paragraph, True) if role != "empty" else None
        log.append({"index": index, "where": "body", "role": role, "reason": reason,
                    "text": paragraph.text.strip()[:70], "before": before[index] if after else None,
                    "after": after, "changed": after is not None and
                    (original_xml[index] != paragraph._p.xml or before[index] != after)})

    seen = set()
    cell_index = 0
    for table_index, table in enumerate(doc.tables):
        for row in table.rows:
            for cell in row.cells:
                # Merged cells report the same <w:tc> several times. Keep the
                # element itself in the set: id() values are recycled once the
                # proxy is collected, which silently skips unrelated cells.
                tc = cell._tc
                if tc in seen:
                    continue
                seen.add(tc)
                for paragraph in cell.paragraphs:
                    text = paragraph.text.strip()
                    role = "empty" if not text else "table_text"
                    before = describe_format(paragraph) if text else None
                    if text:
                        format_paragraph(paragraph, formats["table_text"])
                    log.append({"index": f"T{table_index}.{cell_index}", "where": "table",
                                "role": role, "reason": "table cell", "text": text[:60],
                                "before": before,
                                "after": describe_format(paragraph) if text else None,
                                "changed": bool(text) and before != describe_format(paragraph)})
                cell_index += 1
    return log, [saved_roles.get(paragraph._p) for paragraph in doc.paragraphs]


SKIP_ANCESTORS = (qn("w:del"), qn("w:moveFrom"), qn("w:txbxContent"))


def iter_runs(paragraph):
    """Every visible run in the paragraph, including runs inside hyperlinks and
    fields. python-docx's ``paragraph.runs`` only yields direct children, which
    silently leaves hyperlinked text at its original font and size."""
    for element in paragraph._p.iter(qn("w:r")):
        node = element.getparent()
        skip = False
        while node is not None and node is not paragraph._p:
            if node.tag in SKIP_ANCESTORS:
                skip = True
                break
            node = node.getparent()
        if not skip:
            yield Run(element, paragraph)


def _border(tag, points):
    """A w:top / w:bottom / ... border element; points None means no line."""
    el = OxmlElement(tag)
    if points is None:
        el.set(qn("w:val"), "nil")
        return el
    el.set(qn("w:val"), "single")
    el.set(qn("w:sz"), str(int(round(points * 8))))  # eighths of a point
    el.set(qn("w:space"), "0")
    el.set(qn("w:color"), "000000")
    return el


def header_row_count(table, override=None):
    """Rows that form the header block: repeated-header marks first, then a
    grouped first row (merged or blank) sitting above a fully filled row."""
    rows = table.rows
    if not rows:
        return 0
    if override:
        return max(1, min(override, len(rows)))
    count = 0
    for row in rows:
        tr_pr = row._tr.trPr
        if tr_pr is not None and tr_pr.find(qn("w:tblHeader")) is not None:
            count += 1
        else:
            break
    if count:
        return count
    if len(rows) >= 3:
        first_cells = table._tbl.tr_lst[0].tc_lst
        merged = any(
            int(tc.tcPr.gridSpan.val) > 1
            for tc in first_cells
            if tc.tcPr is not None and tc.tcPr.gridSpan is not None
        )
        first = [c.text.strip() for c in rows[0].cells]
        second = [c.text.strip() for c in rows[1].cells]
        if (merged or any(not t for t in first)) and all(second):
            return 2
    return 1


def make_three_line(table, top_pt, mid_pt, header_rows):
    """Three-line table: 1 pt rules top and bottom, 0.5 pt under the header
    block, no vertical or inner rules. Cell borders are set explicitly because
    they override the table-level borders a table style may impose."""
    tbl_pr = table._tbl.tblPr
    old = tbl_pr.find(qn("w:tblBorders"))
    if old is not None:
        tbl_pr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for tag, points in (("w:top", top_pt), ("w:left", None), ("w:bottom", top_pt),
                        ("w:right", None), ("w:insideH", None), ("w:insideV", None)):
        borders.append(_border(tag, points))
    tbl_pr.insert_element_before(
        borders, "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook",
        "w:tblCaption", "w:tblDescription",
    )

    rows = table.rows
    last = len(rows) - 1
    for index, row in enumerate(rows):
        seen = set()
        for cell in row.cells:
            tc = cell._tc
            if tc in seen:
                continue
            seen.add(tc)
            tc_pr = tc.get_or_add_tcPr()
            previous = tc_pr.find(qn("w:tcBorders"))
            if previous is not None:
                tc_pr.remove(previous)
            cell_borders = OxmlElement("w:tcBorders")
            top = top_pt if index == 0 else None
            bottom = mid_pt if index == header_rows - 1 else None
            if index == last:
                bottom = top_pt
            cell_borders.append(_border("w:top", top))
            cell_borders.append(_border("w:left", None))
            cell_borders.append(_border("w:bottom", bottom))
            cell_borders.append(_border("w:right", None))
            tc_pr.insert_element_before(
                cell_borders, "w:shd", "w:noWrap", "w:tcMar", "w:textDirection",
                "w:tcFitText", "w:vAlign", "w:hideMark",
            )
    return header_rows


def set_normal_style(doc, spec):
    style = doc.styles["Normal"]
    rfonts = style.element.get_or_add_rPr().get_or_add_rFonts()
    rfonts.attrib.clear()
    for attr, value in (("ascii", LATIN), ("hAnsi", LATIN), ("eastAsia", spec.cjk), ("cs", LATIN)):
        rfonts.set(qn("w:" + attr), value)
    style.font.size = Pt(spec.size)
    fmt = style.paragraph_format
    fmt.line_spacing = spec.line
    fmt.space_before = Pt(spec.space_before)
    fmt.space_after = Pt(spec.space_after)
    set_first_line_indent(style.element.get_or_add_pPr(), spec.indent_chars, spec.size)


def protected_fields(doc):
    root = doc.element
    return (
        [node.text for node in root.iter(qn("w:instrText"))
         if not (node.text or "").lstrip().upper().startswith("SEQ ")],
        [node.text for node in root.iter(qn("w:fldData"))],
    )


def verify(doc, formats, roles):
    """Check serialized styles, list links and effective formatting."""
    problems = []
    if len(doc.paragraphs) != len(roles):
        return ["paragraph count changed"]
    if any(item and item[0].startswith("heading") for item in roles):
        abstract, instance = list_bindings(numbering(doc))
        if abstract is None:
            return ["missing linked heading list"]
        for depth in range(3):
            style = doc.styles[STYLES[f"heading{depth + 1}"]]
            links = abstract.findall(f'./{qn("w:lvl")}[@{qn("w:ilvl")}="{depth}"]/{qn("w:pStyle")}')
            if (number_id(style.element.pPr) != instance.numId or len(links) != 1
                    or links[0].get(qn("w:val")) != style.style_id):
                problems.append(f"{style.name} is not linked to list level {depth + 1}")
    default_alignment = document_alignment(doc)
    for index, (paragraph, item) in enumerate(zip(doc.paragraphs, roles)):
        if item is None or item[0] == "empty":
            continue
        role, alignment = item
        spec = formats[role]
        inherited = role in STYLES
        fmt = paragraph.style.paragraph_format if inherited else paragraph.paragraph_format
        state = describe_format(paragraph, inherited)
        if inherited:
            style = paragraph.style
            if style.name != STYLES[role]:
                problems.append(f"[{index}] expected style {STYLES[role]}")
            base = style.base_style
            if base is None or base.name != UNINDENTED_STYLE or base.base_style is not None:
                problems.append(f"[{index}] {role} must use a base independent of Normal")
            if paragraph._p.pPr is not None and paragraph._p.pPr.ind is not None:
                problems.append(f"[{index}] {role} overrides the style's indent")
        if state["sizes"] != [spec.size] or state["line"] is None or abs(float(state["line"]) - spec.line) > 0.01:
            problems.append(f"[{index}] {role} font/spacing {state}")
        if (fmt.first_line_indent != Pt(spec.size * spec.indent_chars)
                or state["indent_chars"] != spec.indent_chars):
            problems.append(f"[{index}] {role} first-line indent")
        if (fmt.space_before, fmt.space_after) != (Pt(spec.space_before), Pt(spec.space_after)):
            problems.append(f"[{index}] {role} paragraph spacing")
        if effective_alignment(paragraph, default_alignment) != alignment:
            problems.append(f"[{index}] {role} alignment")
    return problems


# ---- command line --------------------------------------------------------

def summarize(log):
    counts = {}
    changed = {}
    for row in log:
        counts[row["role"]] = counts.get(row["role"], 0) + 1
        if row["changed"]:
            changed[row["role"]] = changed.get(row["role"], 0) + 1
    return counts, changed


def write_report(path, log):
    lines = ["index\twhere\trole\treason\tbefore_size\tbefore_line\tafter_size\tafter_line\tbefore_indent_chars\tafter_indent_chars\tchanged\ttext"]
    for row in log:
        b = row.get("before") or {}
        a = row.get("after") or {}
        lines.append("\t".join([
            str(row["index"]), row["where"], row["role"], row["reason"],
            ",".join(f"{x:g}" for x in b.get("sizes", [])) or "",
            "" if b.get("line") is None else f"{float(b['line']):g}",
            ",".join(f"{x:g}" for x in a.get("sizes", [])) or "",
            "" if a.get("line") is None else f"{float(a['line']):g}",
            "" if b.get("indent_chars") is None else f"{b['indent_chars']:g}",
            "" if a.get("indent_chars") is None else f"{a['indent_chars']:g}",
            "yes" if row["changed"] else "no",
            row["text"].replace("\t", " "),
        ]))
    with path.open("x", encoding="utf-8") as report:
        report.write("\n".join(lines) + "\n")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("--preset", type=int, choices=(1, 2), default=2, help="1 = 三号/1.5倍, 2 = 小三/1.2倍")
    parser.add_argument("--output", type=Path, help="Write the revised DOCX here; omit for a preview")
    parser.add_argument("--report", type=Path, help="Write a TSV classification and change log")
    parser.add_argument("--overrides", type=Path, help='JSON {"paragraph_index": "role"} to force a role')
    parser.add_argument("--title-paragraph", action="append", type=int, default=[],
                        help="Force this paragraph index to be the title (repeatable)")
    parser.add_argument("--references-style", action="append", default=["bibliography", "endnote", "参考文献"],
                        help="Style-name substrings treated as the reference list")
    parser.add_argument("--caption-mode", choices=tuple(LABELS),
                        help="Caption language and document type; default follows each original label")
    parser.add_argument("--heading-bold", action="store_true",
                        help="Keep headings bold; default follows the preset (黑体, not bold)")
    parser.add_argument("--no-normal-style", action="store_true",
                        help="Leave the Normal style untouched")
    parser.add_argument("--no-three-line-tables", action="store_true",
                        help="Keep the tables' existing borders")
    parser.add_argument("--header-rows", type=int,
                        help="Header row count for every table (default: detect per table)")
    parser.add_argument("--rule-top", type=float, default=1.0,
                        help="Top and bottom rule weight in points (default 1.0)")
    parser.add_argument("--rule-mid", type=float, default=0.5,
                        help="Rule under the header block in points (default 0.5)")
    parser.add_argument("--quiet", action="store_true", help="Only print totals")
    args = parser.parse_args()

    if args.source.suffix.lower() != ".docx":
        parser.error("Source must be a .docx file.")
    if not args.source.exists():
        parser.error(f"Source not found: {args.source}")
    if args.output is not None and args.output.suffix.lower() != ".docx":
        parser.error("--output must be a .docx path.")
    if args.output is not None and args.output.exists():
        parser.error("Output already exists. Choose a new filename.")
    if args.report is not None and args.output is not None and args.report.resolve() == args.output.resolve():
        parser.error("Output and report must use different paths.")
    if args.report is not None and args.report.exists():
        parser.error("Report already exists. Choose a new filename.")

    doc = Document(str(args.source))
    formats = preset(args.preset)
    overrides = {}
    if args.overrides:
        overrides = json.loads(args.overrides.read_text(encoding="utf-8-sig"))
        unknown = {k: v for k, v in overrides.items() if v not in formats and v != "empty"}
        if unknown:
            parser.error(f"Unknown roles in overrides: {sorted(set(unknown.values()))}")

    title_indexes = set(args.title_paragraph)
    if any(not key.isdecimal() or int(key) >= len(doc.paragraphs) for key in overrides):
        parser.error("Override keys must be existing body paragraph indices.")

    original_fields = protected_fields(doc)
    try:
        log, roles = apply_preset(doc, formats, title_indexes, tuple(args.references_style),
                                  args.heading_bold, overrides, args.caption_mode)
    except ValueError as error:
        parser.error(str(error))
    if not args.no_normal_style:
        set_normal_style(doc, formats["body"])

    table_info = []
    if not args.no_three_line_tables:
        for index, table in enumerate(doc.tables):
            header_rows = header_row_count(table, args.header_rows)
            make_three_line(table, args.rule_top, args.rule_mid, header_rows)
            table_info.append((index, len(table.rows), len(table.columns), header_rows))

    counts, changed = summarize(log)
    print(f"preset {args.preset} | paragraphs={len(doc.paragraphs)} tables={len(doc.tables)}")
    for role in ("title", "heading1", "heading2", "heading3", "body", "caption",
                 "table_note", "references", "table_text", "empty"):
        if role in counts:
            print(f"  {role:11s} {counts[role]:4d}  changed {changed.get(role, 0):4d}")

    suspicious = [r for r in log if "review:" in r["reason"] or r["reason"].startswith("number-like")]
    if suspicious and not args.quiet:
        print("review these:")
        for row in suspicious[:15]:
            print(f"  [{row['index']}] {row['reason']}: {row['text'][:50]}")

    if table_info and not args.quiet:
        print(f"three-line tables ({args.rule_top:g} pt outer, {args.rule_mid:g} pt under header):")
        for index, rows, columns, header_rows in table_info:
            print(f"  table {index}: {rows}x{columns}, header rows {header_rows}")

    if args.output is None:
        if args.report:
            write_report(args.report, log)
        print("preview only — DOCX unchanged. Add --output to save.")
        return

    buffer = BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    saved = Document(buffer)
    problems = verify(saved, formats, roles)
    if protected_fields(saved) != original_fields:
        problems.append("existing field instructions or field data changed")
    if problems:
        for problem in problems[:15]:
            print(f"verification: {problem}", file=sys.stderr)
        sys.exit(2)
    with args.output.open("xb") as out:
        out.write(buffer.getbuffer())
    if args.report:
        write_report(args.report, log)
    print(f"saved {args.output}")
    print("verification: paragraph styles, numbering links, typography and existing field data")


if __name__ == "__main__":
    main()
