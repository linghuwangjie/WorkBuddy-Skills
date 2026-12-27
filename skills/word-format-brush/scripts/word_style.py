"""word格式刷（word-format-brush）统一 Word 版式核心实现。

版式基准：现行交付版《一种智算刀片的多模式自配置方法、装置及存储介质_技术交底书v2.docx》
与《一种无交换芯片的双扩展槽智算刀片_技术交底书.docx》。

所有常量与 OOXML 处理集中于此，三个入口脚本共用，保证单一事实来源。
"""
import io
import os
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

from tencent_docx import Document
from tencent_docx.shared import Cm, Pt

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# ---- 版式常量 ----
TITLE_TEXT = "技术交底书"
PAGE_W_CM, PAGE_H_CM = 21.0, 29.7          # A4
MARGIN_TB_CM, MARGIN_LR_CM = 2.2, 2.5
LINE_PT = 21                                # 固定行距 21 磅 = 420 twips
LINE_TWIPS = 420
BODY_FIRST_LINE_TWIPS = 480                 # 小四 12pt × 2 字符
BORDER_SZ = "12"                            # 1.5 磅 = 12 × 1/8 磅
BORDER_COLOR = "CBCDD1"
BORDER_VAL = "single"

FONT_HEAD = "黑体"
FONT_BODY = "宋体"
SIZE_TITLE_PT = 14                          # 四号
SIZE_HEAD_PT = 14                           # 四号
SIZE_BODY_PT = 12                           # 小四
SIZE_CAPTION_PT = 10.5                      # 五号
SIZE_TABLE_PT = 9                           # 小五

# alignment: 0=左, 1=居中, 3=两端对齐
ALIGN_LEFT, ALIGN_CENTER, ALIGN_BOTH = 0, 1, 3


def is_caption(t):
    return bool(re.match(r"^(图|表)\s*\d+\s", t.strip()))


def has_image(p):
    try:
        return bool(p._block().get("para", {}).get("contains_image"))
    except Exception:
        return False


def format_doc(doc, keep_title=False):
    """对 tencent-docx Document 实例套用全套版式（不改写正文内容）。

    keep_title=True 时保留首行文字，仅统一其居中/黑体四号/不加粗；
    默认首行文字由 apply_ooxml 规范为「技术交底书」。
    """
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(PAGE_W_CM), Cm(PAGE_H_CM)
    sec.top_margin = sec.bottom_margin = Cm(MARGIN_TB_CM)
    sec.left_margin = sec.right_margin = Cm(MARGIN_LR_CM)

    # 首个非空段落为文档首行标题
    first_idx = next((i for i, p in enumerate(doc.paragraphs) if p.text.strip()), 0)

    groups = {"title": [], "Heading 1": [], "Heading 2": [], "Heading 3": [],
              "Heading 4": [], "body": [], "caption": []}
    for i, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        sn = p.style.name if p.style else "Normal"
        if i == first_idx and not has_image(p):
            groups["title"].append(p._id)
        elif sn in groups:
            groups[sn].append(p._id)
        elif is_caption(t):
            groups["caption"].append(p._id)
        else:
            groups["body"].append(p._id)

    cfg = {
        "title": (FONT_HEAD, SIZE_TITLE_PT, False),
        "Heading 1": (FONT_HEAD, SIZE_HEAD_PT, False),
        "Heading 2": (FONT_HEAD, SIZE_HEAD_PT, False),
        "Heading 3": (FONT_HEAD, SIZE_HEAD_PT, False),
        "Heading 4": (FONT_HEAD, SIZE_HEAD_PT, False),
        "body": (FONT_BODY, SIZE_BODY_PT, False),
        "caption": (FONT_HEAD, SIZE_CAPTION_PT, False),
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
                      font_family=FONT_BODY, font_size=SIZE_TABLE_PT, bold=False)
    if header_ids:
        doc.call_tool("doc_update_text_property", paragraph_ids=header_ids,
                      font_family=FONT_HEAD, font_size=SIZE_TABLE_PT, bold=False)

    for i, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        sn = p.style.name if p.style else "Normal"
        pf = p.paragraph_format
        if has_image(p):
            pf.alignment = ALIGN_CENTER
            pf.first_line_indent = Pt(0)
            continue
        if i == first_idx:
            pf.alignment = ALIGN_CENTER
            pf.first_line_indent = Pt(0)
            pf.line_spacing = Pt(LINE_PT)
        elif sn.startswith("Heading"):
            pf.alignment = ALIGN_LEFT
            pf.first_line_indent = Pt(0)
            pf.line_spacing = Pt(LINE_PT)
        elif is_caption(t):
            pf.alignment = ALIGN_CENTER
            pf.first_line_indent = Pt(0)
            pf.line_spacing = Pt(LINE_PT)
        else:
            pf.alignment = ALIGN_BOTH
            pf.first_line_indent = Pt(24)
            pf.line_spacing = Pt(LINE_PT)

    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    pf = p.paragraph_format
                    pf.alignment = ALIGN_CENTER
                    pf.first_line_indent = Pt(0)
                    pf.line_spacing = 1.0


def _border_xml(edges):
    return "<w:tcBorders>" + "".join(
        '<w:%s w:val="%s" w:color="%s" w:sz="%s" w:space="0"/>' % (e, BORDER_VAL, BORDER_COLOR, BORDER_SZ)
        for e in edges) + "</w:tcBorders>"


def _table_borders_xml():
    return "<w:tblBorders>" + "".join(
        '<w:%s w:val="%s" w:color="%s" w:sz="%s" w:space="0"/>' % (e, BORDER_VAL, BORDER_COLOR, BORDER_SZ)
        for e in ("top", "left", "bottom", "right", "insideH", "insideV")) + "</w:tblBorders>"


def _disable_bold(xml_str):
    xml_str = re.sub(r"<w:b\s*/>|<w:b\s+w:val=\"(?:1|true|on)\"\s*/>", '<w:b w:val="0"/>', xml_str)
    xml_str = re.sub(r"<w:bCs\s*/>|<w:bCs\s+w:val=\"(?:1|true|on)\"\s*/>", '<w:bCs w:val="0"/>', xml_str)
    return xml_str


def _set_first_title(document_xml, title):
    """将正文首个含文字段落的文字设为 title，保留段落与 run 样式。"""
    body_m = re.search(r"(<w:body>)(.*)(</w:body>)", document_xml, re.S)
    if not body_m:
        return document_xml
    body = body_m.group(2)
    pm = re.search(r"<w:p\b[^>]*>.*?</w:p>", body, re.S)
    if not pm:
        return document_xml
    p0 = pm.group(0)
    ts = list(re.finditer(r"(<w:t[^>]*>)(.*?)(</w:t>)", p0, re.S))
    if not ts:
        return document_xml
    new_p0 = p0
    # 从后往前清空多余 w:t，保留首个并设置标题文字
    for m in reversed(ts[1:]):
        new_p0 = new_p0[:m.start(2)] + new_p0[m.end(2):]
    m0 = ts[0]
    new_p0 = new_p0[:m0.start(2)] + title.replace("&", "&amp;").replace("<", "&lt;") + new_p0[m0.end(2):]
    return document_xml[:body_m.start(2)] + body.replace(p0, new_p0, 1) + document_xml[body_m.end(2):]


def _patch_table(tbl_xml):
    pr_m = re.search(r"<w:tblPr>.*?</w:tblPr>", tbl_xml, re.S)
    if pr_m:
        pr = pr_m.group(0)
        if "<w:jc " in pr:
            pr = re.sub(r"<w:jc\b[^>]*/>", '<w:jc w:val="center"/>', pr, count=1)
        else:
            pr = re.sub(r"(<w:tblW[^>]*/>)", lambda m: m.group(1) + '<w:jc w:val="center"/>', pr, count=1)
        bd_m = re.search(r"<w:tblBorders>.*?</w:tblBorders>", pr, re.S)
        if bd_m:
            bd = bd_m.group(0)
            for side in ("top", "left", "bottom", "right"):
                bd = re.sub(r'(<w:%s\b[^>]*?w:sz=")\d+(")' % side, r"\g<1>" + BORDER_SZ + r"\2", bd)
            pr = pr[:bd_m.start()] + bd + pr[bd_m.end():]
        else:
            pr = re.sub(r"(<w:tblW[^>]*/>)", lambda m: m.group(1) + _table_borders_xml(), pr, count=1)
        tbl_xml = tbl_xml[:pr_m.start()] + pr + tbl_xml[pr_m.end():]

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
            cb = _border_xml(edges)
            tb_m = re.search(r"<w:tcBorders>.*?</w:tcBorders>", tc, re.S)
            if tb_m:
                new_tc = tc[:tb_m.start()] + cb + tc[tb_m.end():]
            else:
                new_tc = re.sub(r"(<w:tcPr>.*?<w:tcW[^>]*/>)",
                                lambda m: m.group(1) + cb, tc, count=1, flags=re.S)
                if new_tc == tc:
                    new_tc = re.sub(r"(<w:tcPr>)", lambda m: m.group(1) + cb, tc, count=1)
            new_tr0 = new_tr0.replace(tc, new_tc, 1)
        tbl_xml = tbl_xml[:tr0.start()] + new_tr0 + tbl_xml[tr0.end():]
    return tbl_xml


def apply_ooxml(path, title=None):
    """后处理 OOXML：首行标题文字、全局取消加粗、表格居中与 1.5 磅外框线。"""
    path = Path(path)
    buf = io.BytesIO()
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(buf, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename in ("word/document.xml", "word/styles.xml"):
                s = data.decode("utf-8")
                s = _disable_bold(s)
                if item.filename == "word/document.xml":
                    if title is not None:
                        s = _set_first_title(s, title)
                    s = re.sub(r"<w:tbl>.*?</w:tbl>", lambda m: _patch_table(m.group(0)), s, flags=re.S)
                data = s.encode("utf-8")
            zout.writestr(item, data)
    payload = buf.getvalue()
    assert zipfile.ZipFile(io.BytesIO(payload)).testzip() is None
    with open(path, "wb") as fp:
        fp.write(payload)


def brush(src, dst=None, title=TITLE_TEXT, keep_title=False, overwrite=False):
    """把 src.docx 按统一版式刷格式并输出至 dst.docx。"""
    src = Path(src)
    if not src.exists():
        raise FileNotFoundError(src)
    if dst is None:
        dst = src if overwrite else src.with_name(src.stem + "_formatted.docx")
    dst = Path(dst)
    dst.parent.mkdir(parents=True, exist_ok=True)
    if dst.exists() and not overwrite and dst.resolve() == src.resolve():
        raise ValueError("目标与源相同，请设置 overwrite=True 或另指定输出路径")
    doc = Document(str(src))
    try:
        format_doc(doc, keep_title=keep_title)
        doc.save(str(dst))
    finally:
        doc.close()
    apply_ooxml(dst, title=None if keep_title else title)
    return dst


# ---- 校验 ----
def _ptext(pe):
    return "".join(t.text or "" for t in pe.iter(W + "t")).strip()


def _pinfo(pe):
    pr = pe.find(W + "pPr")
    ind = pr.find(W + "ind") if pr is not None else None
    sp = pr.find(W + "spacing") if pr is not None else None
    jc = pr.find(W + "jc") if pr is not None else None
    ps = pr.find(W + "pStyle") if pr is not None else None
    szs, fonts, bolds = set(), set(), set()
    for r in pe.iter(W + "r"):
        rpr = r.find(W + "rPr")
        if rpr is not None:
            sz = rpr.find(W + "sz")
            if sz is not None:
                szs.add(int(sz.get(W + "val")) / 2)
            rf = rpr.find(W + "rFonts")
            if rf is not None:
                fonts.add(rf.get(W + "eastAsia") or rf.get(W + "ascii"))
            b = rpr.find(W + "b")
            bolds.add(b.get(W + "val", "1") if b is not None else "inherit")
    return dict(text=_ptext(pe), style=ps.get(W + "val") if ps is not None else "",
                jc=jc.get(W + "val") if jc is not None else None,
                firstLine=ind.get(W + "firstLine") if ind is not None else None,
                line=sp.get(W + "line") if sp is not None else None,
                lineRule=sp.get(W + "lineRule") if sp is not None else None,
                sz=sorted(szs), fonts=sorted(fonts), bold=bolds,
                img=bool(list(pe.iter(W + "drawing")) or list(pe.iter(W + "pict"))))


def verify_docx(path):
    """逐项校验 docx 是否符合 word格式刷规范，返回 (ok, 报告行列表)。"""
    path = Path(path)
    report, fails = [], []
    with zipfile.ZipFile(path) as z:
        bad = z.testzip()
        if bad:
            return False, ["ZIP 损坏: " + bad]
        root = ET.fromstring(z.read("word/document.xml"))
        sroot = ET.fromstring(z.read("word/styles.xml"))
    smap = {st.get(W + "styleId"): st.find(W + "name").get(W + "val")
            for st in sroot.findall(W + "style") if st.find(W + "name") is not None}
    style_bold = [st.get(W + "styleId") for st in sroot.findall(W + "style")
                  if st.find(W + "rPr") is not None and st.find(W + "rPr").find(W + "b") is not None
                  and st.find(W + "rPr").find(W + "b").get(W + "val", "1") != "0"]
    if style_bold:
        fails.append("styles.xml 存在未关闭加粗的样式: " + ",".join(style_bold))
    body = root.find(W + "body")
    ps = [_pinfo(e) for e in body.findall(W + "p")]
    nonempty = [i for i, r in enumerate(ps) if r["text"]]
    first = nonempty[0] if nonempty else 0
    cats = {}
    for i, r in enumerate(ps):
        sn = smap.get(r["style"], "")
        if r["img"]:
            k = "image"
        elif not r["text"]:
            k = "blank"
        elif i == first:
            k = "title"
        elif sn.lower().startswith("heading"):
            k = "heading"
        elif is_caption(r["text"]):
            k = "caption"
        else:
            k = "body"
        cats.setdefault(k, []).append(r)

    expectations = {
        "title":  (FONT_HEAD, SIZE_TITLE_PT, "center", "0", "420"),
        "heading": (FONT_HEAD, SIZE_HEAD_PT, "left", "0", "420"),
        "caption": (FONT_HEAD, SIZE_CAPTION_PT, "center", "0", "420"),
        "body":   (FONT_BODY, SIZE_BODY_PT, "both", str(BODY_FIRST_LINE_TWIPS), "420"),
    }
    for k, lst in cats.items():
        if k in ("blank",):
            continue
        if k == "image":
            bad = [r for r in lst if r["jc"] != "center"]
            if bad:
                fails.append("图片段未全部居中: %d 处" % len(bad))
            report.append("image    n=%-3d jc=%s" % (len(lst), set(x["jc"] for x in lst)))
            continue
        font, sz, jc, fl, line = expectations[k]
        bad = [r for r in lst if (font not in r["fonts"] or sz not in r["sz"] or r["jc"] != jc
                                  or r["firstLine"] != fl or r["line"] != line
                                  or any(b != "0" for b in r["bold"]))]
        if bad:
            fails.append("%s 不合格 %d/%d（首例: %s）" % (k, len(bad), len(lst), bad[0]["text"][:30]))
        report.append("%-8s n=%-3d font=%s sz=%s jc=%s firstLine=%s line=%s bold=%s" % (
            k, len(lst), set(tuple(x["fonts"]) for x in lst), set(tuple(x["sz"]) for x in lst),
            set(x["jc"] for x in lst), set(x["firstLine"] for x in lst),
            set(x["line"] for x in lst), set(tuple(x["bold"]) for x in lst)))
    if ps and (ps[first]["text"] != TITLE_TEXT or ps[first]["jc"] != "center"):
        # keep_title 模式下只强制居中与不加粗
        if ps[first]["jc"] != "center" or any(b != "0" for b in ps[first]["bold"]):
            fails.append("首行未居中或未取消加粗")
    tbls = body.findall(W + "tbl")
    report.append("tables   n=%d" % len(tbls))
    for ti, tbl in enumerate(tbls):
        pr = tbl.find(W + "tblPr")
        jc = pr.find(W + "jc") if pr is not None else None
        bd = pr.find(W + "tblBorders") if pr is not None else None
        outer = [(e.tag.replace(W, ""), e.get(W + "sz")) for e in bd
                 if e.tag.replace(W, "") in ("top", "left", "bottom", "right")] if bd is not None else []
        if jc is None or jc.get(W + "val") != "center" or len(outer) != 4 or any(s != BORDER_SZ for _, s in outer):
            fails.append("T%d 表格未居中或外框线非 1.5 磅" % ti)
        tcs = tbl.findall(W + "tr")[0].findall(W + "tc") if tbl.findall(W + "tr") else []
        hdr = []
        for tc in tcs:
            tcp = tc.find(W + "tcPr")
            cb = tcp.find(W + "tcBorders") if tcp is not None else None
            hdr.append([(e.tag.replace(W, ""), e.get(W + "sz")) for e in cb] if cb is not None else [])
        ok_hdr = bool(hdr) and all(("top", BORDER_SZ) in x and ("bottom", BORDER_SZ) in x for x in hdr) \
            and ("left", BORDER_SZ) in hdr[0] and ("right", BORDER_SZ) in hdr[-1]
        if not ok_hdr:
            fails.append("T%d 表头外框线非 1.5 磅" % ti)
        trows = []
        for ri, tr in enumerate(tbl.findall(W + "tr")):
            for tc in tr.findall(W + "tc"):
                for pe in tc.findall(W + "p"):
                    trows.append((ri, _pinfo(pe)))
        bad_c = [(ri, x["text"][:20]) for ri, x in trows
                 if (FONT_HEAD if ri == 0 else FONT_BODY) not in x["fonts"]
                 or SIZE_TABLE_PT not in x["sz"] or x["jc"] != "center"
                 or any(b != "0" for b in x["bold"])]
        if bad_c:
            fails.append("T%d 表格文字样式不合格 %d 处（首例: %s）" % (ti, len(bad_c), bad_c[0]))
        report.append("  T%d jc=%s outer=%s hdr_ok=%s cells=%d" % (
            ti, jc.get(W + "val") if jc is not None else None, outer, ok_hdr, len(trows)))
    return (len(fails) == 0), report + (["FAIL:"] + ["  - " + f for f in fails] if fails else ["RESULT: PASS"])
