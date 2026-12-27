"""从 Markdown 生成符合 word格式刷 规范的 Word 文档。

支持 [[FIGn]] 独占一行的图片占位符，紧随其后的段落为图题。

用法:
    "$TENCENT_DOCX_PYTHON" md_to_docx.py <md文件> '<{"1":"/abs/fig1.png",...}>' <输出.docx> [--keep-title]
"""
import argparse
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from tencent_docx import Document
from tencent_docx.shared import Cm
from word_style import TITLE_TEXT, apply_ooxml, format_doc, verify_docx


def build(md_path, figmap, dst, keep_title=False):
    md_path, dst = Path(md_path), Path(dst)
    dst.parent.mkdir(parents=True, exist_ok=True)
    md = md_path.read_text(encoding="utf-8")
    parts = re.split(r"\[\[FIG(\d)\]\]", md)
    tmp = md_path.parent / "_word_brush_segment.md"
    doc = Document()
    try:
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
        format_doc(doc, keep_title=keep_title)
        counts = (len(doc.paragraphs), len(doc.tables), len(doc.inline_shapes))
        doc.save(str(dst))
    finally:
        doc.close()
        if tmp.exists():
            tmp.unlink()
    apply_ooxml(dst, title=None if keep_title else TITLE_TEXT)
    return counts


def main():
    ap = argparse.ArgumentParser(description="Markdown → word格式刷 规范 docx")
    ap.add_argument("md")
    ap.add_argument("figmap", help='JSON 字符串，如 \'{"1":"/abs/fig1.png"}\'；无图传 \'{}\'')
    ap.add_argument("output")
    ap.add_argument("--keep-title", action="store_true")
    args = ap.parse_args()
    counts = build(args.md, json.loads(args.figmap), args.output, keep_title=args.keep_title)
    ok, lines = verify_docx(args.output)
    print("SAVED %s | paragraphs=%d | tables=%d | images=%d" % ((Path(args.output).name,) + counts))
    print("\n".join(lines))
    if not ok:
        sys.exit(1)


if __name__ == "__main__":
    main()
