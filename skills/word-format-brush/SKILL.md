---
name: word-format-brush
description: "word格式刷——所有 Word（.docx/.doc）文档输出与编辑的统一强制版式规范。凡生成、创建、改写、排版、美化、另存或审阅任何 Word 文件（技术交底书、专利文件、报告、合同、说明书、方案、纪要等），必须第一时间加载本技能，按其版式输出或回刷并校验。提供已有 docx 一键刷格式、Markdown 转合规 docx、版式逐项校验脚本。"
---

# word格式刷

本技能固化了现行交付稿的 Word 版式。**以后所有输出的 Word 文件均须符合本规范**；无论是新建、从 Markdown 转换，还是编辑/美化已有文档，最终交付前都应通过 `verify_docx.py` 校验为 `PASS`。

详细 OOXML 参数与易错点见 `references/format_spec.md`。

## 一、版式要求速查

| 类别 | 字体/字号 | 对齐 | 缩进 | 行距 | 加粗 |
| --- | --- | --- | --- | --- | --- |
| 首行「技术交底书」 | 黑体四号 14pt | 居中 | 0 | 固定 21 磅 | 否 |
| 其余各级标题 | 黑体四号 14pt | 左对齐 | 0 | 固定 21 磅 | 否 |
| 正文 | 宋体小四 12pt | 两端对齐 | 首行 2 字符（480 twips） | 固定 21 磅 | 否 |
| 图片段落 | — | 居中 | 0 | — | — |
| 图题 / 表题 | 黑体五号 10.5pt | 居中 | 0 | 固定 21 磅 | 否 |
| 表头 | 黑体小五 9pt | 居中 | 0 | 单倍行距 | 否 |
| 表内容 | 宋体小五 9pt | 居中 | 0 | 单倍行距 | 否 |

- 页面：A4（21 × 29.7 cm），上下 2.2 cm、左右 2.5 cm。
- 表格居中；表格外框线与表头行外框线均为 **1.5 磅实线**（`w:sz="12"`，色 `CBCDD1`）。
- 样式级与 run 级加粗全部显式关闭（`w:b w:val="0"`），防止从 Heading 样式继承加粗。
- 首行文字默认规范为「技术交底书」；非交底书文档用 `--keep-title` 保留原文字。

## 二、运行环境

脚本依赖会话提供的 `tencent-docx` 环境，统一用 `$TENCENT_DOCX_PYTHON` 解释执行：

```bash
PY="$TENCENT_DOCX_PYTHON"
S="C:/Users/wangjie/.workbuddy/skills/word-format-brush/scripts"
```

若 `$TENCENT_DOCX_PYTHON` 未设置，先按 `workbuddy-docx` 技能的方式获取本地 `tencent-docx` Python 路径。

## 三、三个入口脚本

### 1. 已有 Word 一键刷格式（format_docx.py）

```bash
"$PY" "$S/format_docx.py" <输入.docx> [-o <输出.docx>] [--overwrite] [--title 标题] [--keep-title]
```

- 默认另存 `<原名>_formatted.docx`，不覆盖原件；`--overwrite` 原地覆盖。
- 默认首行文字设为「技术交底书」；`--keep-title` 保留原首行文字。
- 执行后自动调用校验并打印逐类结果；不合规退出码 1。
- 若文件被 WPS/Word 占用，报 `PermissionError`，改用 `-o` 另存或先关闭文档。

### 2. Markdown 生成合规 Word（md_to_docx.py）

```bash
"$PY" "$S/md_to_docx.py" <md文件> '<{"1":"/abs/fig1.png",...}>' <输出.docx> [--keep-title]
```

- 无图时图片映射传 `'{}'`。
- 图片占位符 `[[FIG1]]` 独占一行，紧随其后的段落为图题；图片宽 14.5 cm 居中插入。
- 生成后自动套用本版式并校验。

### 3. 版式校验（verify_docx.py）

```bash
"$PY" "$S/verify_docx.py" <a.docx> [b.docx ...]
```

逐类检查字体、字号、对齐、首行缩进、行距、加粗、图片居中、表格居中与 1.5 磅外框线，全部通过返回 0。

## 四、强制工作流

1. **新建 Word**：用 `md_to_docx.py` 从 Markdown 生成，或用 `workbuddy-docx` 的编辑能力生成后立即执行 `format_docx.py`。
2. **编辑/美化已有 Word**：先备份原件，完成内容编辑后执行 `format_docx.py -o <交付路径>`（或 `--overwrite`）。
3. **交付前门禁**：对最终文件执行 `verify_docx.py`，必须 `PASS` 才能交付。
4. 与其他技能配合：`patent-review` 负责专利审查与内容修订，其输出同样须经本技能刷格式与校验。

## 五、注意事项

- 脚本以 OOXML 后处理保证 `w:b=0` 与边框/居中写入，不要仅依赖 API 的 `bold=False`。
- 若输入文档首段为空或含封面元素，脚本以首个非空文本段作为首行标题。
- 输出前确认目标文件未被 WPS/Word 锁定；锁定情况下另存新文件，不得静默失败。
