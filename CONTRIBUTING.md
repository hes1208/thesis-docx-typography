# 贡献说明 Contributing

## 范围

本仓库的引擎做三件事：判定段落角色、把标题与题注迁移到 Word 原生结构、按预设写入版式。
以下改动通常会被接受：

- 新的分类规则，前提是附上能复现误判的最小样例。
- 新的预设（例如某校研究生院规定的版式），前提是补进 `references/presets.md` 与 `tests/`。
- 修 bug，尤其是「写完文件但格式没生效」这类静默失败。

以下改动需要先讨论：

- 放宽「不覆盖输出」「写出前重新校验」「编号不符即中止」这三条约束。
- 引入第三方依赖（目前只依赖 `python-docx`）。
- 动图内文字、页眉页脚、公式排版——这些明确不在范围内。

## 提交前

```bash
python -m unittest discover -s tests -v
python scripts/test_native_word.py
python -m compileall scripts tests
```

两套测试都必须全绿（当前 12 项）。新增功能请一并加测试，测试样本必须在运行时用
`python-docx` 生成，**不得提交真实稿件**。

## 代码约定

- 只用标准库与 `python-docx`。
- 处理 run 一律走 `iter_runs(paragraph)`，不要用 `paragraph.runs`——后者取不到
  `w:hyperlink` 与 `w:fldSimple` 内的文本，会造成静默漏改。
- 有段落样式的角色（标题、题注）把格式写在样式上；其余角色写在段落与 run 上。
  两条路径都要在 `verify()` 里覆盖，否则「写出成功但 Word 显示不对」不会被发现。
- 迁移编号属于结构性改动，只能在确认唯一相邻对象后执行；拿不准就标记 `review:`，
  不要猜。
- 中文与英文注释均可，但对外输出（CLI 提示）与文档保持一致语言。

## 报告问题

请附：预设编号与题注模式、`python scripts/apply_typography.py 原稿.docx --preset N`
的完整输出、被判错或待复核段落的文本（脱敏即可）。带真实稿件的完整复现最有用，
但请先删掉与研究内容相关的部分。
