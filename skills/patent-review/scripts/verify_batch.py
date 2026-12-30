# -*- coding: utf-8 -*-
"""批量交底书验收门禁。

用法:
    "$TENCENT_DOCX_PYTHON" verify_batch.py <总清单.docx> <待验收目录> [...] [--backup <备份目录>] [--no-fig-check]

检查项：
  1) 文件名与总清单“名称”列 100% 一致（跳过 ~$ 锁文件）；
  2) 每件 word-format-brush 版式校验 PASS；
  3) 无“说明：本交底书”“6、不明确项”“满装”“一种一种”残留；
  4) 第 1 章标题设置 page_break_before；
  5) 每件含 1 幅图（可用 --no-fig-check 关闭）；
  6) 若给 --backup，则按 md5_*.txt 校验备份数量与 MD5。
"""
import hashlib
import sys
from pathlib import Path

import docx

STYLE_DIR = Path("C:/Users/wangjie/.workbuddy/skills/word-format-brush/scripts")
BAD_TOKENS = ("说明：本交底书", "6、不明确项", "满装", "一种一种")
H1_PREFIX = "1、技术背景"


def verify_style(path):
    sys.path.insert(0, str(STYLE_DIR))
    from word_style import verify_docx
    return verify_docx(str(path))


def verify_backup(backup_dir):
    backup_dir = Path(backup_dir)
    files = sorted(p for p in backup_dir.glob("*.docx") if not p.name.startswith("~$"))
    md5files = list(backup_dir.parent.glob("md5_*.txt")) + list(backup_dir.glob("md5_*.txt"))
    if not md5files:
        return "NO_MD5_FILE", len(files)
    lines = [x.strip() for x in md5files[0].read_text(encoding="utf-8").splitlines() if "*" in x]
    expected = {}
    for ln in lines:
        h, name = ln.split("*", 1)
        expected[name.strip()] = h.strip()
    mism = []
    for name, h in expected.items():
        p = backup_dir / name
        if not p.exists():
            mism.append(name + ":MISSING")
        elif hashlib.md5(p.read_bytes()).hexdigest() != h:
            mism.append(name + ":MD5_DIFF")
    return ("MD5_ALL_MATCH" if not mism else "MISMATCH=" + ",".join(mism)), len(files)


def main():
    args = sys.argv[1:]
    list_path = Path(args[0])
    dirs = []
    backup = None
    fig_check = True
    table_idx = None
    i = 1
    while i < len(args):
        if args[i] == "--backup":
            backup = args[i + 1]
            i += 2
        elif args[i] == "--no-fig-check":
            fig_check = False
            i += 1
        elif args[i] == "--table":
            table_idx = int(args[i + 1])
            i += 2
        else:
            dirs.append(Path(args[i]))
            i += 1
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    from polish_docx import collect_names
    if table_idx is None:
        names = set(collect_names(list_path))
    else:
        d = docx.Document(str(list_path))
        names = {r.cells[2].text.strip() for r in d.tables[table_idx].rows[1:] if r.cells[2].text.strip()}
    files = [p for d in dirs for p in sorted(d.glob("*.docx")) if not p.name.startswith("~$")]
    got = {p.stem for p in files}
    print("NAME_MATCH=%s list=%d got=%d" % (got == names, len(names), len(got)))
    if got != names:
        print("  MISSING=", sorted(names - got))
        print("  EXTRA=", sorted(got - names))
    bad = []
    for p in files:
        ok, _ = verify_style(p)
        d = docx.Document(str(p))
        txt = "\n".join(x.text for x in d.paragraphs)
        hits = [t for t in BAD_TOKENS if t in txt]
        pb = any(x.text.strip().startswith(H1_PREFIX) and x.paragraph_format.page_break_before for x in d.paragraphs)
        nimg = len(d.inline_shapes)
        if not ok or hits or not pb or (fig_check and nimg != 1):
            bad.append((p.name, "style=%s hits=%s pagebreak=%s img=%d" % (ok, hits, pb, nimg)))
    print("DOCX_BAD=%d" % len(bad))
    for b in bad:
        print("  ", b[0], b[1])
    if backup:
        res, cnt = verify_backup(backup)
        print("BACKUP count=%d result=%s" % (cnt, res))
    sys.exit(1 if (got != names or bad) else 0)


if __name__ == "__main__":
    main()
