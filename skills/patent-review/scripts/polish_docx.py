# -*- coding: utf-8 -*-
"""交底书交付版式处理与按清单表格名称重命名。

用法:
    "$TENCENT_DOCX_PYTHON" polish_docx.py layout <docx文件或目录>
    "$TENCENT_DOCX_PYTHON" polish_docx.py rename-by-list <总清单.docx> <待改名目录> [...] [--dry-run]

layout 执行三件事：
  1) 删除封面信息表下的“说明：本交底书为专利挖掘阶段的交底材料……”段落；
  2) 删除末尾“6、不明确项”整节（若存在）；
  3) 在“1、技术背景…”标题段设置 page_break_before，使缩略语与第 1 章分页隔开。
"""
import sys
from pathlib import Path

import docx

NOTE_PREFIXES = ("说明：本交底书为专利挖掘阶段的交底材料",)
UNCLEAR_HEAD = "6、不明确项"
H1_PREFIX = "1、技术背景"


def _delete_paragraph(p):
    if hasattr(p, "delete"):
        p.delete()
    else:
        p._element.getparent().remove(p._element)


def _set_paragraph_text(p, text):
    runs = p.runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r.text = ""
    else:
        p.add_run(text)


def apply_layout(path, remove_unclear=True):
    """就地处理单个 docx，返回 (删除说明段数, 删除不明确项段数, 是否设置分页符)。"""
    path = Path(path)
    d = docx.Document(str(path))
    notes = [p for p in d.paragraphs if p.text.startswith(NOTE_PREFIXES)]
    for p in notes:
        _delete_paragraph(p)
    n_unclear = 0
    if remove_unclear:
        idx = [i for i, p in enumerate(d.paragraphs) if p.text.strip().lstrip("#").strip() == UNCLEAR_HEAD]
        if idx:
            start = idx[0]
            tail = list(d.paragraphs[start:])
            for p in tail:
                _delete_paragraph(p)
            n_unclear = len(tail)
    heads = [p for p in d.paragraphs if p.text.strip().startswith(H1_PREFIX)]
    assert len(heads) == 1, (path.name, "第1章标题数量=%d" % len(heads))
    heads[0].paragraph_format.page_break_before = True
    d.save(str(path))
    return len(notes), n_unclear, True


def collect_names(list_path):
    """从总清单的所有“名称”列收集交底书名称（自动跳过表头）。"""
    d = docx.Document(str(list_path))
    names = []
    for tbl in d.tables:
        if not tbl.rows:
            continue
        hdr = [c.text.strip() for c in tbl.rows[0].cells]
        if "名称" not in hdr:
            continue
        col = hdr.index("名称")
        for row in tbl.rows[1:]:
            if col < len(row.cells):
                v = row.cells[col].text.strip()
                if v and v != "名称":
                    names.append(v)
    return names


def rename_by_list(list_path, dirs, dry_run=False):
    """按名称列逐字匹配重命名目录下 docx（跳过 ~$ 锁文件）。"""
    names = collect_names(list_path)
    assert len(names) == len(set(names)), "清单中存在重名"
    plan = []
    for d in dirs:
        d = Path(d)
        for p in sorted(d.glob("*.docx")):
            if p.name.startswith("~$"):
                continue
            stem = p.stem
            hits = [n for n in names if n in stem]
            assert len(hits) == 1, (p.name, "名称匹配数=%d" % len(hits), hits[:3])
            target = p.parent / (hits[0] + ".docx")
            plan.append((p, target))
    targets = [t for _, t in plan]
    assert len(targets) == len(set(targets)), "重命名目标存在冲突"
    for src, dst in plan:
        if src != dst:
            print("RENAME", src.name, "->", dst.name)
            if not dry_run:
                src.replace(dst)
    print("PLAN=%d DRY_RUN=%s" % (len(plan), dry_run))
    return plan


def main():
    cmd = sys.argv[1]
    if cmd == "layout":
        target = Path(sys.argv[2])
        files = sorted(target.glob("*.docx")) if target.is_dir() else [target]
        files = [p for p in files if not p.name.startswith("~$")]
        assert files, "未找到 docx"
        for p in files:
            try:
                n1, n2, pb = apply_layout(p)
                print("OK", p.name[:32], "note=%d unclear=%d pagebreak=%s" % (n1, n2, pb))
            except Exception as e:
                print("FAIL", p.name[:32], str(e)[-160:])
    elif cmd == "rename-by-list":
        dry = "--dry-run" in sys.argv
        args = [a for a in sys.argv[3:] if a != "--dry-run"]
        rename_by_list(sys.argv[2], args, dry_run=dry)
    else:
        print("Usage: polish_docx.py layout <path> | rename-by-list <list.docx> <dir...> [--dry-run]", file=sys.stderr)
        sys.exit(2)


if __name__ == "__main__":
    main()
