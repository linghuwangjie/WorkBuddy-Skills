"""校验 Word 文档是否符合 word格式刷 规范。

用法:
    "$TENCENT_DOCX_PYTHON" verify_docx.py <file1.docx> [file2.docx ...]
全部通过返回 0；任一不合格返回 1。
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from word_style import verify_docx


def main():
    if len(sys.argv) < 2:
        print("Usage: verify_docx.py <file.docx> [...]", file=sys.stderr)
        sys.exit(2)
    all_ok = True
    for arg in sys.argv[1:]:
        p = Path(arg)
        ok, lines = verify_docx(p)
        print("== %s: %s" % (p.name, "PASS" if ok else "FAIL"))
        print("\n".join(lines))
        all_ok &= ok
    sys.exit(0 if all_ok else 1)


if __name__ == "__main__":
    main()
