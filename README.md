# thesis-docx-typography

[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![Validate script](https://github.com/hes1208/thesis-docx-typography/actions/workflows/validate.yml/badge.svg)](https://github.com/hes1208/thesis-docx-typography/actions/workflows/validate.yml)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue.svg)](https://www.python.org/)

An AI skill that applies a fixed Chinese thesis layout to an existing Word
document — not by repainting runs, but by wiring the document to Word's own
styles, one multilevel list and `SEQ` caption fields, so the numbering keeps
working after the file leaves the script.

[中文说明](#中文说明) · [Presets](references/presets.md) · [Changelog](CHANGELOG.md)

## What it does

1. **Classifies every paragraph** into title, heading 1–3, body, caption, table
   note, table cell, reference or empty — by style first, then by numbering form for
   hand-typed headings, with `--overrides` for the exceptions.
2. **Migrates to native Word structures.** The title takes `Title`, the three
   heading levels take `Heading 1`–`Heading 3` and share one multilevel list
   (`1.` / `1.1` / `1.1.1`); the hand-typed prefix is removed from the text and
   replaced by the list. Captions take `Caption` and `SEQ` fields, so
   renumbering survives later edits.
3. **Applies the preset** — font, size, line spacing, first-line indent,
   paragraph spacing, alignment — for each role, on the style where the role
   has one.
4. **Draws three-line tables**: 1 pt top and bottom, 0.5 pt under the header
   block, no vertical or inner rules.
5. **Verifies before writing.** The generated file is reopened and checked
   style by style, list link by list link, indent by indent; any mismatch or
   any change to existing field instructions aborts with exit code 2 and
   nothing is written.

## Two presets

| Role | Preset 1 (三号/1.5) | Preset 2 (小三/1.2) |
| --- | --- | --- |
| Title | 三号 黑体 + TNR, 1.5 line, 4 pt after | 小三 黑体 + TNR, 1.2 line, 4 pt after |
| Heading 1 | 小三, 1.5 line | 四号, 1.2 line |
| Heading 2 | 四号, 1.5 line | 小四, 1.2 line |
| Heading 3 | 小四, 1.5 line | 五号, 1.2 line |
| Body | 小四 宋体 + TNR, 1.5 line, 2-char indent | 五号, 1.2 line, 2-char indent |
| Captions | 五号, single, bold, centred | 小五, single, bold, centred |
| Table cells / notes | 五号, single | 小五, single |
| References | 五号 (one step under the body) | 小五 (one step under the body) |

Full tables, including 段前/段后 and alignment, are in
[`references/presets.md`](references/presets.md). "One step under the body" is
derived from the body size through the Chinese point ladder, so changing a
preset never leaves the reference list at a stale size.

## Caption modes

| Mode | Table caption | Figure caption |
| --- | --- | --- |
| `zh-main` | 表1 排放因子 | 图1 研究框架 |
| `en-main` | Table 1 \| Emission factors | Figure 1 \| Framework |
| `zh-si` | 表S1 … | 图S1 … |
| `en-si` | Supplementary Table 1 \| … | Supplementary Figure 1 \| … |

Chinese labels are followed by one half-width space; English labels by ` | `.
Table and figure sequences are independent. When a caption is renumbered, the
same label in body text is updated too, and the run reports the old→new map.

## Install

The skill is a folder; the folder name must equal the `name` in `SKILL.md`
(`thesis-docx-typography`).

| Host | Target directory |
| --- | --- |
| WorkBuddy | `~/.workbuddy/skills/thesis-docx-typography` |
| Codex | `~/.codex/skills/thesis-docx-typography` |
| Other assistants | the folder their skill loader watches |

```bash
git clone https://github.com/hes1208/thesis-docx-typography.git \
  ~/.workbuddy/skills/thesis-docx-typography
pip install python-docx
```

## Usage

Preview first — this writes nothing:

```bash
python scripts/apply_typography.py "manuscript.docx" --preset 2 --report preview.tsv
```

Then write a revised copy under a new name:

```bash
python scripts/apply_typography.py "manuscript.docx" --preset 2 \
  --caption-mode zh-main --output "manuscript_formatted.docx" --report log.tsv
```

| Flag | Purpose |
| --- | --- |
| `--preset {1,2}` | Which layout to apply (default 2) |
| `--output PATH` | Write the revised DOCX; omitted = preview only |
| `--report PATH` | TSV with role, reason, before/after size, line, indent, changed |
| `--overrides JSON` | Force roles, e.g. `{"12": "heading3", "37": "body"}` |
| `--title-paragraph N` | Treat paragraph N as the title (repeatable) |
| `--caption-mode` | Caption language and document part |
| `--header-rows N` | Header block height for every table |
| `--rule-top` / `--rule-mid` | Override 1 pt / 0.5 pt rule weights |
| `--heading-bold` | Keep headings bold (default: 黑体 weight, not bold) |
| `--no-three-line-tables` | Keep the original borders |
| `--no-normal-style` | Leave the `Normal` style untouched |
| `--quiet` | Totals only |

## What it refuses to do

These are safeguards, not limitations to work around:

- **Never overwrites.** An existing `--output` or `--report` path is an error.
- **Never guesses a broken heading sequence.** A heading whose hand-typed
  number disagrees with its position (`1.2` as the first second-level heading)
  stops the run before anything is written.
- **Never merges two caption sequences silently.** Manual and native (`SEQ`)
  captions in the same label sequence, or duplicate numbers, abort.
- **Never renumbers a caption that has no unique adjacent object.** A caption
  next to a floating figure or a text box is flagged for review instead.
- **Never touches protected markup.** Comments, tracked changes, bookmarks,
  equations and existing `ENDNOTE`/`REF` field instructions are preserved; a
  post-write comparison of field instructions catches any drift.
- **Never reformats chemical formulas or cross-references.** Pair it with the
  companion skills below.

## Behaviour changes in v0.2.0

v0.1.0 painted runs directly and kept the hand-typed numbering. v0.2.0 is a
rewrite around native Word structures:

| | v0.1.0 | v0.2.0 |
| --- | --- | --- |
| Headings | plain paragraphs, prefix kept | `Heading 1`–`Heading 3` + one multilevel list, prefix removed from text |
| Captions | plain paragraphs | `Caption` style + `SEQ` fields, renumbered by object order |
| Body references | untouched | renumbered with the captions |
| Numbering checks | none | mismatched or duplicate numbers abort |
| Caption modes | — | `zh-main` / `en-main` / `zh-si` / `en-si` |
| Verification | font size only | styles, list links, indents, spacing, alignment, field data |

Practical consequence: in plain-text exports the heading number now comes from
the list, so it disappears when the list is stripped. If a downstream system
needs literal numbers in the text, use v0.1.0 semantics instead of this version.

## Requirements and limits

Python 3.10+ and `python-docx`; no Word installation required to write the
file. Line spacing is multiple (1.2 / 1.5), so a document that still has a
`w:docGrid` will paginate slightly differently from a bare multiple. Tables
whose header uses several rows need `--header-rows` when the first row is not
merged and not blank — the preview prints the detected header height per table,
check it before writing.

## Companion skills

- [format-academic-docx](https://github.com/hes1208/format-academic-docx) —
  chemical formulas, super/subscripts, units and thousands separators.
- [audit-academic-docx-crossrefs](https://github.com/hes1208/audit-academic-docx-crossrefs) —
  verifies figure, table and section cross-references.

Typical order: audit references → apply this layout → normalise notation.

## License

MIT — see [LICENSE](LICENSE).

---

## 中文说明

这是一个 AI 技能：把既有的中文毕业论文 Word 文档统一到固定版式。它不是逐段刷字体，
而是把文档接到 Word 自己的段落样式、一个多级列表和 `SEQ` 题注域上，使编号在脚本交出文件
之后仍然可用。

### 它做五件事

1. **逐段判定角色**：总标题、一至三级标题、正文、题注、表注、表格内容、参考文献、空段。
   先看样式，再按编号形态识别手打标题，例外用 `--overrides` 指定。
2. **迁移到 Word 原生结构**：总标题用 `Title`，三级标题用 `Heading 1`–`Heading 3` 并共用
   一个多级列表（`1.` / `1.1` / `1.1.1`），文字里手打的编号被移除、改由列表呈现；题注用
   `Caption` 样式加 `SEQ` 域，日后增删图表可继续编号。
3. **套用预设**：按角色设置中西文字体、字号、行距、首行缩进、段前段后与对齐；有样式的角色
   写在样式上，其余写在段落上。
4. **画三线表**：上下 1 磅，表头块下方 0.5 磅，无竖线、无其他横线；表头块可为两行。
5. **写出前自检**：重新打开生成的文件，逐段核对样式、列表链接、缩进、行距、对齐，并比对
   原有域指令；任何不符即以退出码 2 中止，不落盘。

### 两套预设

| 角色 | 格式1（三号/1.5） | 格式2（小三/1.2） |
| --- | --- | --- |
| 总标题 | 三号 黑体+TNR，1.5 行，段后 4 磅 | 小三 黑体+TNR，1.2 行，段后 4 磅 |
| 一级标题 | 小三，1.5 行 | 四号，1.2 行 |
| 二级标题 | 四号，1.5 行 | 小四，1.2 行 |
| 三级标题 | 小四，1.5 行 | 五号，1.2 行 |
| 正文 | 小四 宋体+TNR，1.5 行，缩进 2 字符 | 五号，1.2 行，缩进 2 字符 |
| 表题、图题 | 五号，单倍，加粗居中 | 小五，单倍，加粗居中 |
| 表格内容、表注 | 五号，单倍 | 小五，单倍 |
| 参考文献 | 五号（正文下一档） | 小五（正文下一档） |

完整的段前段后与对齐要求见 [`references/presets.md`](references/presets.md)。「比正文小一号」
由正文字号沿字号阶梯推导，改预设时参考文献不会停留在旧字号。

### 题注模式

| 模式 | 表题 | 图题 |
| --- | --- | --- |
| `zh-main` | 表1 排放因子 | 图1 研究框架 |
| `en-main` | Table 1 \| Emission factors | Figure 1 \| Framework |
| `zh-si` | 表S1 … | 图S1 … |
| `en-si` | Supplementary Table 1 \| … | Supplementary Figure 1 \| … |

中文标签后接一个半角空格，英文标签后接 ` | `；表与图各自独立编号。题注改号时，正文中指向
该图表的同一标签序号一并更正，运行报告中给出旧号到新号的映射。

### 安装

技能就是一个目录，目录名须与 `SKILL.md` 中的 `name` 一致（`thesis-docx-typography`）。

| 宿主 | 目标目录 |
| --- | --- |
| WorkBuddy | `~/.workbuddy/skills/thesis-docx-typography` |
| Codex | `~/.codex/skills/thesis-docx-typography` |
| 其他助手 | 其技能加载器监视的目录 |

```bash
git clone https://github.com/hes1208/thesis-docx-typography.git \
  ~/.workbuddy/skills/thesis-docx-typography
pip install python-docx
```

### 用法

先预览，不落盘：

```bash
python scripts/apply_typography.py "原稿.docx" --preset 2 --report 预览.tsv
```

确认分类与题注改号无误后，再写出新文件：

```bash
python scripts/apply_typography.py "原稿.docx" --preset 2 \
  --caption-mode zh-main --output "原稿_修订.docx" --report 分类清单.tsv
```

参数说明见上表的英文部分：`--preset` 选版式，`--output` 缺省即预览，`--report` 输出逐段
清单，`--overrides` 强制角色，`--header-rows` 指定表头行数，`--rule-top` / `--rule-mid`
改线宽，`--no-three-line-tables` 保留原边框。

### 它明确拒绝做的事

- **不覆盖已有文件**：`--output` 或 `--report` 路径已存在即报错。
- **不为错误的标题序号兜底**：手打序号与位置不符（如首个二级标题写成 `1.2`）时直接中止。
- **不静默合并两套题注序号**：同一标签下混用手打题注与 `SEQ` 题注，或出现重号，即中止。
- **不猜没有唯一相邻对象的题注**：浮动图、文本框旁的题注只标记待复核，不移动、不改号。
- **不动受保护内容**：批注、修订、书签、公式与既有 `ENDNOTE`/`REF` 域原样保留，写出后比对
  域指令以发现漂移。
- **不处理化学式与交叉引用**：这两项交给下列姊妹技能。

### v0.2.0 的行为变更

v0.1.0 是逐 run 刷格式并保留手打编号；v0.2.0 改为原生结构：标题套用三级标题样式并接入
多级列表（文字中的编号被移除）、题注改用 `Caption` 与 `SEQ` 域并按对象顺序重编、正文引用
随之同步、编号不符或重号即中止、新增四种题注模式、写出前按样式与列表链接逐项核对。

实际影响：转成纯文本时标题编号来自列表，列表一旦被剥离，编号就消失。若下游系统必须读到
字面编号，应使用 v0.1.0 的做法，而不是这一版。

### 依赖与边界

依赖 Python 3.10+ 与 `python-docx`，写出文件不需要安装 Word。行距为多倍行距（1.2 / 1.5），
若原稿仍启用文档网格（`w:docGrid`），分页会与纯多倍行距的估算略有差异。表头为多行、且首行
既无合并也无空单元格时，需显式给出 `--header-rows`——预览会逐表打印识别到的表头行数，
写出前请核对。

### 姊妹技能

- [format-academic-docx](https://github.com/hes1208/format-academic-docx)：化学式、上下标、
  计量单位与千分位。
- [audit-academic-docx-crossrefs](https://github.com/hes1208/audit-academic-docx-crossrefs)：
  图表与章节交叉引用核查。

建议顺序：先核引用，再套版式，最后统一记法。

### 许可

MIT，见 [LICENSE](LICENSE)。
