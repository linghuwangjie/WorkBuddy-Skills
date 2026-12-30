# WorkBuddy Skills

WorkBuddy 自定义技能（Skills）集合，便于版本管理与跨设备复用。

## 技能列表

| 技能 | 路径 | 说明 |
| --- | --- | --- |
| `patent-review` | `skills/patent-review/` | 技术交底书/专利文件审查、授权概率评估、重复与单一性诊断、专利合并重命名与内容补强；含已分案批量交底书逐件审查、数据评估、术语与版式统一、按清单名称重建提交目录与一键验收（另附分发包 `patent-review.zip`） |
| `word-format-brush`（word格式刷） | `skills/word-format-brush/` | 所有 Word 文档的统一强制版式规范：一键刷格式、Markdown 转合规 docx、版式逐项校验（首行居中「技术交底书」、正文首行缩进 2 字符、表格与图片居中、1.5 磅外框线、标题与表头不加粗） |

## 安装方式

将 `skills/` 下对应技能目录复制到 WorkBuddy 用户级技能目录：

- Windows：`%USERPROFILE%\.workbuddy\skills\`
- macOS / Linux：`~/.workbuddy/skills/`

例如安装 `patent-review`：

```bash
cp -r skills/patent-review ~/.workbuddy/skills/
```

复制后重启或刷新 WorkBuddy 会话，即可通过「专利审查」「交底书分析」等场景触发。

## patent-review 运行环境

脚本依赖会话提供的 `$TENCENT_DOCX_PYTHON`（含 `tencent-docx` 库）；批量重绘附图另依赖 Pillow 与中文字体：

```bash
PY="$TENCENT_DOCX_PYTHON"
S="skills/patent-review/scripts"
# 只读提取与修订稿生成
"$PY" "$S/extract_docx.py" <源目录> <分析目录>
"$PY" "$S/build_docx.py" <md文件> '<图片JSON>' <输出docx>

# 批量审查与重建配套脚本
"$PY" "$S/draw_figures.py"            # 提供 draw_units() 无箭头组成关系总线图、draw_flow() 方法流程图
"$PY" "$S/polish_docx.py" layout <docx文件>          # 删除封面表下说明段与第 6 节、第 1 章标题加分页符
"$PY" "$S/polish_docx.py" rename-by-list <总清单.docx> <目录...> [--dry-run]
"$PY" "$S/verify_batch.py" <总清单.docx> <目录> --table 3 --backup <备份目录>
```

批量审查清单、实质矛盾诊断模式与数据评估口径见 `skills/patent-review/references/batch_review.md`。若当前会话无该 Python 环境，按 `SKILL.md` 指引改用 `workbuddy-docx` 的本地编辑通道读取，不自行安装依赖。

## word格式刷 运行环境与用法

同样依赖 `$TENCENT_DOCX_PYTHON`：

```bash
PY="$TENCENT_DOCX_PYTHON"
S="skills/word-format-brush/scripts"
"$PY" "$S/format_docx.py" <输入.docx> -o <输出.docx>
"$PY" "$S/md_to_docx.py" <md文件> '<图片JSON>' <输出.docx>
"$PY" "$S/verify_docx.py" <输出.docx>
```

## 目录结构

```
.
├── README.md
├── .gitignore
├── patent-review.zip
└── skills/
    ├── patent-review/
    │   ├── SKILL.md
    │   ├── references/
    │   │   ├── checklist.md
    │   │   └── batch_review.md
    │   └── scripts/
    │       ├── extract_docx.py
    │       ├── build_docx.py
    │       ├── draw_figures.py
    │       ├── polish_docx.py
    │       └── verify_batch.py
    └── word-format-brush/
        ├── SKILL.md
        ├── references/format_spec.md
        └── scripts/
            ├── word_style.py
            ├── format_docx.py
            ├── md_to_docx.py
            └── verify_docx.py
```

## 免责声明

技能中的授权概率与审查建议均为经验评估，不构成法律意见；正式申请以专利代理师检索与国家知识产权局审查结论为准。
