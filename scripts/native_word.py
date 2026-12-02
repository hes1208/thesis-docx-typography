"""Reuse Word paragraph styles, a linked multilevel list, and SEQ captions."""

from __future__ import annotations

import re
from collections import defaultdict
from copy import deepcopy

from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import CONTENT_TYPE, RELATIONSHIP_TYPE
from docx.opc.packuri import PackURI
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.parts.numbering import NumberingPart
from docx.shared import Pt, RGBColor
from docx.text.paragraph import Paragraph


STYLES = {"title": "Title", "heading1": "Heading 1", "heading2": "Heading 2",
          "heading3": "Heading 3", "caption": "Caption"}
LIST_NAME = "Thesis Heading Numbering"
UNINDENTED_STYLE = "Thesis Unindented"
LABELS = {
    "zh-main": {"table": "表", "figure": "图"},
    "en-main": {"table": "Table", "figure": "Figure"},
    "zh-si": {"table": "表S", "figure": "图S"},
    "en-si": {"table": "Supplementary Table", "figure": "Supplementary Figure"},
}
CAPTION_LABEL = r"(?:表[ \t]*[SＳ]?|图[ \t]*[SＳ]?|(?:Supplementary[ \t]+)?(?:Table|Figure|Fig\.?))"
LABEL_AND_NUMBER = rf"(?P<label>{CAPTION_LABEL})[ \t]*(?P<number>[0-9０-９]+)"
CAPTION_PREFIX = re.compile(rf"^[ \t]*{LABEL_AND_NUMBER}(?![0-9０-９]|\.[0-9])"
                            r"(?P<separator>[ \t]*[|｜:：][ \t]*|[ \t]*)(?=[^\s|｜:：])", re.I)
CAPTION_REFERENCE = re.compile(rf"(?<![A-Za-z]){LABEL_AND_NUMBER}(?![0-9０-９A-Za-z]|\.[0-9])", re.I)
NARRATIVE = re.compile(r"^(?:显示|表明|可见|给出|列出|汇总|说明|呈现|对比|比较|中[，,的所列展显可报其有]|为|是|"
                       r"shows?\b|lists?\b|presents?\b|reports?\b|summari[sz]es?\b)", re.I)
SEQ = re.compile(r'^\s*SEQ\s+(?:"([^"]+)"|([^\s\\]+))', re.I)
PROTECTED = tuple(qn(tag) for tag in (
    "w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:pPrChange", "w:rPrChange",
    "w:bookmarkStart", "w:bookmarkEnd", "w:commentRangeStart", "w:commentRangeEnd",
    "w:commentReference", "w:fldSimple", "w:sectPr",
))
TEXT = qn("w:t")
TAB = qn("w:tab")


def elem(tag, value=None, **attrs):
    node = OxmlElement("w:" + tag)
    if value is not None:
        node.set(qn("w:val"), str(value))
    for key, value in attrs.items():
        node.set(qn("w:" + key), str(value))
    return node


def without(element, names):
    if element is not None:
        for name in names:
            node = element.find(qn("w:" + name))
            if node is not None:
                element.remove(node)


def outline_role(paragraph):
    return next((role for role, name in STYLES.items() if paragraph.style.name == name), None)


def get_style(doc, role):
    name = STYLES[role]
    if name in doc.styles:
        return doc.styles[name]
    return doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH, builtin=True)


def set_first_line_indent(ppr, chars, size):
    """Write both units to override Word's character-based inheritance."""
    ind = ppr.get_or_add_ind()
    for attr in ("hanging", "hangingChars"):
        ind.attrib.pop(qn("w:" + attr), None)
    ind.set(qn("w:firstLine"), str(Pt(size * chars).twips))
    ind.set(qn("w:firstLineChars"), str(100 * chars))


def unindented_style(doc):
    """Provide a base whose inheritance never leads to the two-character body indent."""
    normal = doc.styles["Normal"]
    if UNINDENTED_STYLE in doc.styles:
        base = doc.styles[UNINDENTED_STYLE]
    else:
        base = doc.styles.add_style(UNINDENTED_STYLE, WD_STYLE_TYPE.PARAGRAPH)
        for properties in (normal.element.pPr, normal.element.rPr):
            if properties is not None:
                base.element.append(deepcopy(properties))
        without(base.element.pPr, ("ind", "numPr", "outlineLvl"))
    base.base_style = None
    base.next_paragraph_style = normal
    base.hidden = True
    set_first_line_indent(base.element.get_or_add_pPr(), 0, 0)
    return base


def set_style(doc, role, spec, latin):
    style = get_style(doc, role)
    style.base_style = unindented_style(doc)
    style.next_paragraph_style = doc.styles["Normal"]
    style.quick_style = True
    fmt = style.paragraph_format
    fmt.space_before = Pt(spec.space_before)
    fmt.space_after = Pt(spec.space_after)
    fmt.line_spacing = spec.line
    fmt.left_indent = fmt.right_indent = Pt(0)
    ppr = style.element.get_or_add_pPr()
    ind = ppr.get_or_add_ind()
    for attr in ("start", "end", "startChars", "endChars"):
        ind.attrib.pop(qn("w:" + attr), None)
    for attr in ("leftChars", "rightChars"):
        ind.set(qn("w:" + attr), "0")
    set_first_line_indent(ppr, spec.indent_chars, spec.size)
    if spec.center:
        fmt.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if role != "caption":
        fmt.keep_with_next = True
    fmt.keep_together = True

    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    rfonts.attrib.clear()
    for attr, value in (("ascii", latin), ("hAnsi", latin), ("eastAsia", spec.cjk), ("cs", latin)):
        rfonts.set(qn("w:" + attr), value)
    style.font.size = Pt(spec.size)
    without(rpr, ("szCs",))
    rpr.find(qn("w:sz")).addnext(elem("szCs", int(spec.size * 2)))
    style.font.bold = spec.bold
    style.font.cs_bold = spec.bold
    style.font.italic = False
    # Stock Word headings can inherit theme color or an italic linked style.
    # Make style defaults match the original manuscript's plain black typography.
    if role.startswith("heading") or role == "caption":
        style.font.color.rgb = RGBColor(0, 0, 0)
    if role.startswith("heading"):
        level = int(role[-1]) - 1
        without(ppr, ("outlineLvl",))
        ppr.insert_element_before(elem("outlineLvl", level), "w:divId", "w:cnfStyle",
                                  "w:rPr", "w:sectPr", "w:pPrChange")
        # Built-in character counterparts can otherwise override the paragraph style.
        link = style.element.find(qn("w:link"))
        if link is not None and (linked := doc.styles.get_by_id(link.get(qn("w:val")), WD_STYLE_TYPE.CHARACTER)):
            if linked.style_id == link.get(qn("w:val")):
                linked.font.size = style.font.size
                linked.font.bold = spec.bold
                linked.font.italic = False
                fonts = linked.element.get_or_add_rPr().get_or_add_rFonts()
                fonts.attrib.clear()
                fonts.attrib.update(rfonts.attrib)
    return style


def use_style(paragraph, style, role, runs):
    paragraph.style = style
    ppr = paragraph._p.pPr
    without(ppr, ("spacing", "ind", "contextualSpacing", "keepLines", "outlineLvl"))
    if role == "caption":
        without(ppr, ("jc",))
    else:
        without(ppr, ("keepNext",))
    for rpr in [ppr.find(qn("w:rPr")), *(run._r.rPr for run in runs)]:
        without(rpr, ("rFonts", "sz", "szCs", "b", "bCs"))


def numbering(doc):
    try:
        return doc.part.part_related_by(RELATIONSHIP_TYPE.NUMBERING).element
    except KeyError:
        root = parse_xml(f"<w:numbering {nsdecls('w')}/>")
        package = doc.part.package
        name = PackURI("/word/numbering.xml")
        if any(part.partname == name for part in package.parts):
            name = package.next_partname("/word/numbering%d.xml")
        part = NumberingPart(name, CONTENT_TYPE.WML_NUMBERING, root, package)
        doc.part.relate_to(part, RELATIONSHIP_TYPE.NUMBERING)
        return root


def list_bindings(root):
    for abstract in root.findall(qn("w:abstractNum")):
        name = abstract.find(qn("w:name"))
        if name is not None and name.get(qn("w:val")) == LIST_NAME:
            aid = abstract.get(qn("w:abstractNumId"))
            nums = root.xpath(f'./w:num[w:abstractNumId/@w:val="{aid}"]')
            if len(nums) == 1:
                return abstract, nums[0]
            raise ValueError("Thesis heading list has multiple or missing numbering instances")
    return None, None


def number_id(ppr):
    if ppr is not None and ppr.numPr is not None and ppr.numPr.numId is not None:
        return ppr.numPr.numId.val
    return None


def bind_heading_styles(doc, styles):
    root = numbering(doc)
    abstract, num = list_bindings(root)
    num_id = num.numId if num is not None else None
    for role in ("heading1", "heading2", "heading3"):
        if number_id(styles[role].element.pPr) not in (None, 0, num_id):
            raise ValueError(f"{styles[role].name} uses another Word list; review its binding before migrating")

    if abstract is None:
        aid = max((int(n.get(qn("w:abstractNumId"))) for n in root.findall(qn("w:abstractNum"))),
                  default=-1) + 1
        abstract = elem("abstractNum", abstractNumId=aid)
        abstract.append(elem("multiLevelType", "multilevel"))
        abstract.append(elem("name", LIST_NAME))
        root.insert_element_before(abstract, "w:num", "w:numIdMac")
        num_id = root.add_num(aid).numId

    for depth, text in enumerate(("%1.", "%1.%2", "%1.%2.%3")):
        style = styles[f"heading{depth + 1}"]
        level = next((node for node in abstract.findall(qn("w:lvl"))
                      if node.get(qn("w:ilvl")) == str(depth)), None)
        if level is None:
            level = elem("lvl", ilvl=depth)
            abstract.append(level)
        for child in list(level):
            level.remove(child)
        level.append(elem("start", 1))
        level.append(elem("numFmt", "decimal"))
        # Omitting lvlRestart uses the preceding level. Desktop Word rendered
        # lower heading levels blank when redundant explicit restarts were present.
        level.extend((elem("pStyle", style.style_id), elem("suff", "space"),
                      elem("lvlText", text), elem("lvlJc", "left")))
        ppr = elem("pPr")
        ppr.append(elem("ind", left=0, leftChars=0))
        set_first_line_indent(ppr, 0, 0)
        level.append(ppr)
        numpr = style.element.get_or_add_pPr().get_or_add_numPr()
        numpr.get_or_add_ilvl().val = depth
        numpr.get_or_add_numId().val = num_id
    return num_id


def replace_literal(paragraph, start, end, value):
    """Change only literal top-level run text. Refuse fields and anchored markup."""
    p = paragraph._p
    # Comments and bookmarks near an edited prefix or reference require review.
    if any(n.tag in PROTECTED for n in p.iter()):
        return False
    cursor = depth = covered = 0
    edits = []
    for child in p:
        if child.tag == qn("w:pPr"):
            continue
        if child.tag != qn("w:r"):
            cursor += len(child.text or "")
            continue
        for node in child:
            if node.tag == qn("w:fldChar"):
                field_type = node.get(qn("w:fldCharType"))
                depth += (field_type == "begin") - (field_type == "end")
                continue
            if node.tag not in (TEXT, TAB):
                continue
            text = (node.text or "") if node.tag == TEXT else "\t"
            left, right = max(start, cursor), min(end, cursor + len(text))
            insert_here = start == end and cursor <= start < cursor + len(text)
            if left < right or insert_here:
                if depth:
                    return False
                edits.append((node, text, left - cursor, right - cursor))
                covered += right - left
            cursor += len(text)
    if covered != end - start or not edits:
        return False
    # Include hyperlinks and content containers in the consistency check. Positions
    # calculated from Paragraph.text must describe the same text as these run atoms.
    if "".join(child.text or "" for child in p if child.tag == qn("w:r")) != paragraph.text:
        return False
    for node, text, left, right in edits:
        if node.tag == TAB:
            if value:
                literal = elem("t")
                literal.text = value
                literal.set(qn("xml:space"), "preserve")
                node.addprevious(literal)
                value = ""
            node.getparent().remove(node)
            continue
        node.text = text[:left] + value + text[right:]
        value = ""
        if node.text[:1].isspace() or node.text[-1:].isspace():
            node.set(qn("xml:space"), "preserve")
    return True


def label_key(label):
    key = re.sub(r"[ \t]+", "", label).casefold().replace("ｓ", "s").rstrip(".")
    return key.removesuffix("fig") + "figure" if key.endswith("fig") else key


def caption_type(label):
    key = label_key(label)
    mode = "zh" if key[0] in "表图" else "en"
    kind = "table" if key.startswith("表") or "table" in key else "figure"
    si = key.endswith("s") if mode == "zh" else key.startswith("supplementary")
    return kind, f"{mode}-{'si' if si else 'main'}"


def caption_match(paragraph):
    match = CAPTION_PREFIX.match(paragraph.text)
    if match and not NARRATIVE.match(paragraph.text[match.end():]):
        return match
    return None


def seq_label(paragraph):
    instructions = "".join(node.text or "" for node in paragraph._p.iter(qn("w:instrText")))
    simple = [node.get(qn("w:instr"), "") for node in paragraph._p.iter(qn("w:fldSimple"))]
    for instruction in (instructions, *simple):
        match = SEQ.match(instruction)
        if match:
            return match.group(1) or match.group(2)
    return None


def object_kind(block):
    if block.tag == qn("w:tbl"):
        return "table"
    # Associate an image-only block. Paragraphs with mixed body text or grouped
    # floating graphics require a manual check before moving captions.
    if block.tag == qn("w:p") and not (block.text or "").strip():
        if block.xpath("./w:r/w:drawing/wp:inline | ./w:r/w:pict"):
            return "figure"
    return None


def adjacent_object(paragraph, kind):
    """Prefer the required side, stop at the first real block on each side."""
    methods = ("getnext", "getprevious") if kind == "table" else ("getprevious", "getnext")
    for method in methods:
        block = getattr(paragraph._p, method)()
        while block is not None and block.tag == qn("w:p") and not len(block.xpath("./*[not(self::w:pPr)]")):
            block = getattr(block, method)()
        if block is not None and object_kind(block) == kind:
            return block
    return None


def add_caption_label(doc, label, kind):
    settings = doc.settings.element
    captions = settings.find(qn("w:captions"))
    if captions is None:
        captions = elem("captions")
        settings.insert_element_before(captions, "w:readModeInkLockDown", "w:smartTagType",
                                       "sl:schemaLibrary", "w:shapeDefaults", "w:doNotEmbedSmartTags",
                                       "w:decimalSymbol", "w:listSeparator")
    for node in captions.findall(qn("w:caption")):
        if node.get(qn("w:name")) == label:
            return
    entry = elem("caption", name=label, pos="above" if kind == "table" else "below",
                 numFmt="decimal")
    automatic = captions.find(qn("w:autoCaptions"))
    if automatic is None:
        captions.append(entry)
    else:
        automatic.addprevious(entry)


def caption_separator(label):
    return " " if caption_type(label)[1].startswith("zh-") else " | "


def normalize_caption_separator(paragraph, label):
    """Adjust literal text after a native caption number, preserving the SEQ field."""
    match = CAPTION_PREFIX.match(paragraph.text)
    if match is None or label_key(match["label"]) != label_key(label):
        return None
    required = caption_separator(label)
    if match["separator"] == required:
        return False
    return True if replace_literal(paragraph, *match.span("separator"), required) else None


def add_caption_field(paragraph, label, number, old_end):
    if not replace_literal(paragraph, 0, old_end, ""):
        raise ValueError(f"Cannot safely replace caption prefix: {paragraph.text[:65]}")
    prefix = [paragraph.add_run(label + ("" if label[0] in "图表" else " "))._r]
    sequence = f'"{label}"' if " " in label else label
    begin = elem("fldChar", fldCharType="begin")
    instruction = elem("instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = f" SEQ {sequence} \\* ARABIC "
    separator = elem("fldChar", fldCharType="separate")
    for node in (begin, instruction, separator):
        run = paragraph.add_run()._r
        run.append(node)
        prefix.append(run)
    prefix.append(paragraph.add_run(str(number))._r)
    field_end = paragraph.add_run()._r
    field_end.append(elem("fldChar", fldCharType="end"))
    prefix.extend((field_end, paragraph.add_run(caption_separator(label))._r))
    position = 1 if paragraph._p.pPr is not None else 0
    for run in prefix:
        paragraph._p.insert(position, run)
        position += 1


def bind_headings(paragraphs, roles, list_id, heading_number, remarks):
    current = [0, 0, 0]
    for index, (paragraph, role) in enumerate(zip(paragraphs, roles)):
        if not role.startswith("heading"):
            continue
        level = int(role[-1]) - 1
        ppr = paragraph._p.get_or_add_pPr()
        direct = number_id(ppr)
        inherited = number_id(paragraph.style.element.pPr)
        if direct not in (None, 0, list_id):
            raise ValueError(f"Paragraph {index} already belongs to another Word list")
        match = heading_number.match(paragraph.text)
        if direct == 0 or (match is None and inherited != list_id and direct != list_id):
            ppr.get_or_add_numPr().get_or_add_numId().val = 0
            remarks[index] = "heading style; no Arabic prefix to migrate"
            continue
        if level and not current[level - 1]:
            raise ValueError(f"Paragraph {index} has no preceding level {level} heading")
        current[level] += 1
        current[level + 1:] = [0] * (2 - level)
        expected = tuple(current[:level + 1])
        if match is not None and direct != list_id:
            old = tuple(map(int, re.split(r"[.．]", match[1])))
            if old != expected:
                raise ValueError(f"Paragraph {index} heading number {old} does not match {expected}; review")
            if not replace_literal(paragraph, 0, match.start(4), ""):
                raise ValueError(f"Paragraph {index} heading prefix touches protected markup")
        without(ppr, ("numPr",))
        remarks[index] = "Word list " + ".".join(map(str, expected)) + ("." if level == 0 else "")


def bind_captions(doc, paragraphs, roles, mode, remarks):
    candidates = []
    used_objects = set()
    for index, (paragraph, role) in enumerate(zip(paragraphs, roles)):
        if role != "caption":
            continue
        native = seq_label(paragraph)
        match = caption_match(paragraph)
        if not (native or match):
            remarks[index] = "review: Caption style without supported prefix"
            continue
        old_label = native or match["label"]
        kind, inferred_mode = caption_type(old_label)
        target = adjacent_object(paragraph, kind)
        if target is None or target in used_objects:
            remarks[index] = "review: caption has no unique adjacent object"
            continue
        used_objects.add(target)
        label = LABELS[mode or inferred_mode][kind]
        candidates.append((index, paragraph, target, kind, native, match, label))

    manually_numbered = [rec for rec in candidates if not rec[4]]
    existing = {label_key(label) for p in paragraphs if (label := seq_label(p))}
    if any(label_key(label) in existing or label_key(match["label"]) in existing
           for _, _, _, _, _, match, label in manually_numbered):
        raise ValueError("Manual and native captions share a sequence; review before renumbering")
    order = {block: i for i, block in enumerate(doc.element.body)}
    counters = defaultdict(int)
    reference_updates = {}
    for index, paragraph, target, kind, native, match, label in sorted(candidates, key=lambda rec: order[rec[2]]):
        if native:
            updated = normalize_caption_separator(paragraph, native)
            if updated is None:
                remarks[index] = f"review: cannot safely check separator of existing Word SEQ {native}"
            else:
                suffix = "; caption separator updated" if updated else ""
                remarks[index] = f"existing Word SEQ {native}{suffix}"
            continue
        key = label_key(match["label"]), int(match["number"])
        if key in reference_updates:
            raise ValueError(f"Duplicate caption {match['label']}{match['number']}; cannot map references")
        counters[label] += 1
        number = counters[label]
        separator = "" if label[0] in "表图" else " "
        reference_updates[key] = (label, number, separator)
        remarks[index] = f"Word SEQ {match['label']}{match['number']} → {label}{separator}{number}"
        add_caption_field(paragraph, label, number, match.end())
        add_caption_label(doc, label, kind)
        if kind == "table":
            if paragraph._p.getnext() is not target:
                target.addprevious(paragraph._p)
            paragraph.paragraph_format.keep_with_next = True
        else:
            if paragraph._p.getprevious() is not target:
                target.addnext(paragraph._p)
            picture_format = Paragraph(target, paragraph._parent).paragraph_format
            picture_format.keep_with_next = True
            if picture_format.first_line_indent is None:
                set_first_line_indent(target.get_or_add_pPr(), 0, 0)

    omitted = [index for index, reason in remarks.items() if reason.startswith("review:")]
    if manually_numbered and omitted:
        raise ValueError(f"Resolve ambiguous caption candidates before renumbering: {omitted}")
    return reference_updates


def update_references(paragraph, mapping):
    change = []
    for match in reversed(list(CAPTION_REFERENCE.finditer(paragraph.text))):
        old = match["label"], int(match["number"])
        target = mapping.get((label_key(old[0]), old[1]))
        if target is None:
            continue
        label, number, gap = target
        if label_key(label) == label_key(old[0]):
            if old[1] == number:
                continue
            interval, replacement = match.span("number"), str(number)
        else:
            interval, replacement = match.span(), f"{label}{gap}{number}"
        if not replace_literal(paragraph, *interval, replacement):
            raise ValueError(f"Cannot safely update figure/table reference {match[0]!r}")
        change.append(f"{match[0]} → {label}{gap}{number}")
    return change

