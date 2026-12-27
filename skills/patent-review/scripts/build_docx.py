"""将带 [[FIGn]] 图片占位符的 Markdown 构建为格式化 Word 文档。

占位符独占一行，紧随其后的段落作为图题。使用会话提供的 tencent-docx 环境。

用法:
    "$TENCENT_DOCX_PYTHON" build_docx.py <md文件> '<{"1":"/abs/fig1.png",...}>' <输出docx路径>
"""
import json
import re
import sys
from pathlib import Path

from tencent_docx import Document
from tencent_docx.shared import Cm


def format_doc(doc):
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.top_margin = sec.bottom_margin = Cm(2.2)
    sec.left_margin = sec.right_margin = Cm(2.5)

    groups = {"Heading 1": [], "Heading 2": [], "Heading 3": [], "Heading 4": [], "body": [], "caption": []}
    for p in doc.paragraphs:
        t = p.text.strip()
        sn = p.style.name if p.style else "Normal"
        if sn in groups:
            groups[sn].append(p._id)
        elif re.match(r"^图\s*\d+\s", t):
            groups["caption"].append(p._id)
        else:
            groups["body"].append(p._id)

    cfg = {
        "Heading 1": ("黑体", 20, True),
        "Heading 2": ("黑体", 14, True),
        "Heading 3": ("黑体", 12, True),
        "Heading 4": ("黑体", 11, True),
        "body": ("宋体", 10.5, False),
        "caption": ("宋体", 9, False),
    }
    for key, ids in groups.items():
        if ids:
            font, size, bold = cfg[key]
            doc.call_tool("doc_update_text_property", paragraph_ids=ids,
                          font_family=font, font_size=size, bold=bold)

    cell_ids, header_ids = [], []
    for tbl in doc.tables:
        for ri, row in enumerate(tbl.rows):
            for cell in row.cells:
                for p in cell.paragraphs:
                    (header_ids if ri == 0 else cell_ids).append(p._id)
    if cell_ids:
        doc.call_tool("doc_update_text_property", paragraph_ids=cell_ids,
                      font_family="宋体", font_size=9, bold=False)
    if header_ids:
        doc.call_tool("doc_update_text_property", paragraph_ids=header_ids,
                      font_family="黑体", font_size=9, bold=True)

    for p in doc.paragraphs:
        if (p.style and p.style.name == "Heading 1") or re.match(r"^图\s*\d+\s", p.text.strip()):
            p.paragraph_format.alignment = 1


def main():
    if len(sys.argv) < 4:
        print("Usage: build_docx.py <md> '<json image map>' <output.docx>", file=sys.stderr)
        sys.exit(2)
    md_path = Path(sys.argv[1])
    figmap = json.loads(sys.argv[2])
    dst = Path(sys.argv[3])
    dst.parent.mkdir(parents=True, exist_ok=True)

    md = md_path.read_text(encoding="utf-8")
    parts = re.split(r"\[\[FIG(\d)\]\]", md)
    tmp = md_path.parent / "_build_segment.md"
    doc = Document()
    for i in range(0, len(parts), 2):
        seg = parts[i].strip()
        if seg:
            tmp.write_text(seg, encoding="utf-8")
            doc.insert_markdown(tmp)
        if i + 1 < len(parts):
            key = parts[i + 1]
            if key not in figmap:
                raise KeyError("Missing image for [[FIG%s]]" % key)
            doc.add_picture(str(figmap[key]), width=Cm(14.5))
    if tmp.exists():
        tmp.unlink()
    format_doc(doc)
    counts = (len(doc.paragraphs), len(doc.tables), len(doc.inline_shapes))
    doc.save(str(dst))
    doc.close()
    print("SAVED %s | paragraphs=%d | tables=%d | images=%d" % ((dst.name,) + counts))


if __name__ == "__main__":
    main()
