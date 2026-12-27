"""将带 [[FIGn]] 图片占位符的 Markdown 构建为格式化 Word 文档。

占位符独占一行，紧随其后的段落作为图题。使用会话提供的 tencent-docx 环境。

用法:
    "$TENCENT_DOCX_PYTHON" build_docx.py <md文件> '<{"1":"/abs/fig1.png",...}>' <输出docx路径>
"""
import io
import json
import os
import re
import sys
import zipfile
from pathlib import Path

from tencent_docx import Document
from tencent_docx.shared import Cm, Pt


def _is_caption(t):
    return bool(re.match(r"^(图|表)\s*\d+\s", t))


def _has_image(p):
    return bool(p._block().get("para", {}).get("contains_image"))


def format_doc(doc):
    """按 TE 系列文件版式排版。

    首行：黑体四号、居中、不加粗、文字为「技术交底书」；
    其余标题：黑体四号、左对齐、不加粗、行距 21 磅；
    正文：宋体小四、两端对齐、首行缩进 2 字符、行距 21 磅；
    图/表题：黑体五号、不加粗、行距 21 磅；
    表头：黑体小五、居中、不加粗、单倍行距；表内容：宋体小五、居中、单倍行距。
    """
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
        elif _is_caption(t):
            groups["caption"].append(p._id)
        else:
            groups["body"].append(p._id)

    cfg = {
        "Heading 1": ("黑体", 14, False),
        "Heading 2": ("黑体", 14, False),
        "Heading 3": ("黑体", 14, False),
        "Heading 4": ("黑体", 14, False),
        "body": ("宋体", 12, False),
        "caption": ("黑体", 10.5, False),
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
                      font_family="黑体", font_size=9, bold=False)

    # 段落级格式：alignment 0=左, 1=居中, 3=两端对齐
    for idx, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        sn = p.style.name if p.style else "Normal"
        pf = p.paragraph_format
        if _has_image(p):
            pf.alignment = 1
            pf.first_line_indent = Pt(0)
            continue
        if sn.startswith("Heading"):
            pf.alignment = 1 if idx == 0 else 0  # 首行标题居中，其余标题左对齐
            pf.first_line_indent = Pt(0)
            pf.line_spacing = Pt(21)
        elif _is_caption(t):
            pf.alignment = 1
            pf.first_line_indent = Pt(0)
            pf.line_spacing = Pt(21)
        else:
            pf.alignment = 3
            pf.first_line_indent = Pt(24)  # 小四 12pt × 2 字符
            pf.line_spacing = Pt(21)

    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    pf = p.paragraph_format
                    pf.alignment = 1
                    pf.first_line_indent = Pt(0)
                    pf.line_spacing = 1.0


def patch_tables(path):
    """表格居中，表格外框线与表头外框线 1.5 磅（w:sz=12，1/8 磅单位）。"""
    border = '<w:%s w:val="single" w:color="CBCDD1" w:sz="12" w:space="0"/>'

    def fix(tbl_xml):
        pr = re.search(r"<w:tblPr>.*?</w:tblPr>", tbl_xml, re.S).group(0)
        if "<w:jc " not in pr:
            new_pr = re.sub(r"(<w:tblW[^>]*/>)", lambda m: m.group(1) + '<w:jc w:val="center"/>', pr, count=1)
            assert new_pr != pr
            tbl_xml = tbl_xml.replace(pr, new_pr, 1)
        m = re.search(r"<w:tblBorders>.*?</w:tblBorders>", tbl_xml, re.S)
        if m:
            bd = m.group(0)
            for side in ("top", "left", "bottom", "right"):
                bd = re.sub(r'(<w:%s\b[^>]*?w:sz=")\d+(")' % side, r"\g<1>12\2", bd)
            tbl_xml = tbl_xml[:m.start()] + bd + tbl_xml[m.end():]
        tr0 = re.search(r"<w:tr\b[^>]*>.*?</w:tr>", tbl_xml, re.S)
        if tr0:
            tcs = re.findall(r"<w:tc\b[^>]*>.*?</w:tc>", tr0.group(0), re.S)
            new_tr0 = tr0.group(0)
            for idx, tc in enumerate(tcs):
                edges = ["top", "bottom"]
                if idx == 0:
                    edges.append("left")
                if idx == len(tcs) - 1:
                    edges.append("right")
                cb = "<w:tcBorders>" + "".join(border % e for e in edges) + "</w:tcBorders>"
                new_tc = re.sub(r"(<w:tcPr>.*?<w:tcW[^>]*/>)", lambda mm: mm.group(1) + cb, tc, count=1, flags=re.S)
                assert new_tc != tc
                new_tr0 = new_tr0.replace(tc, new_tc, 1)
            tbl_xml = tbl_xml[:tr0.start()] + new_tr0 + tbl_xml[tr0.end():]
        return tbl_xml

    buf = io.BytesIO()
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(buf, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/document.xml":
                s = data.decode("utf-8")
                s = re.sub(r"<w:tbl>.*?</w:tbl>", lambda m: fix(m.group(0)), s, flags=re.S)
                data = s.encode("utf-8")
            zout.writestr(item, data)
    tmp = str(path) + ".tmp"
    with open(tmp, "wb") as fp:
        fp.write(buf.getvalue())
    os.replace(tmp, path)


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
    patch_tables(dst)
    print("SAVED %s | paragraphs=%d | tables=%d | images=%d" % ((dst.name,) + counts))


if __name__ == "__main__":
    main()
