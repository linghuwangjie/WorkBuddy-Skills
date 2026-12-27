# WorkBuddy Skills

WorkBuddy 自定义技能（Skills）集合，便于版本管理与跨设备复用。

## 技能列表

| 技能 | 路径 | 说明 |
| --- | --- | --- |
| `patent-review` | `skills/patent-review/` | 技术交底书/专利文件审查、授权概率评估、重复与单一性诊断、专利合并重命名与内容补强，输出修订版技术交底书与审查报告 |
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

该技能的两个脚本依赖会话提供的 `$TENCENT_DOCX_PYTHON`（含 `tencent-docx` 库），用于 Word 交底书的只读提取与修订稿生成：

```bash
"$TENCENT_DOCX_PYTHON" skills/patent-review/scripts/extract_docx.py <源目录> <分析目录>
"$TENCENT_DOCX_PYTHON" skills/patent-review/scripts/build_docx.py <md文件> '<图片JSON>' <输出docx>
```

若当前会话无该环境，按 `SKILL.md` 指引改用 `workbuddy-docx` 的本地编辑通道读取，不自行安装依赖。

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
└── skills/
    ├── patent-review/
    │   ├── SKILL.md
    │   ├── references/checklist.md
    │   └── scripts/
    │       ├── extract_docx.py
    │       └── build_docx.py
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
