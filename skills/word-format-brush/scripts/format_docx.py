"""word格式刷：对已有 Word 文档刷统一版式。

用法:
    "$TENCENT_DOCX_PYTHON" format_docx.py <输入.docx> [-o <输出.docx>] [--title 标题] [--keep-title] [--overwrite]

默认输出为同目录 <原名>_formatted.docx；--overwrite 表示原地覆盖。
默认把首行文字规范为「技术交底书」；--keep-title 保留原首行文字（仍统一居中、黑体四号、不加粗）。
"""
import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from word_style import TITLE_TEXT, brush, verify_docx


def main():
    ap = argparse.ArgumentParser(description="按 word格式刷 规范重排 Word 文档")
    ap.add_argument("src", help="输入 .docx 路径")
    ap.add_argument("-o", "--output", help="输出 .docx 路径（默认 <原名>_formatted.docx）")
    ap.add_argument("--title", default=TITLE_TEXT, help="首行标题文字（默认：技术交底书）")
    ap.add_argument("--keep-title", action="store_true", help="保留原首行文字")
    ap.add_argument("--overwrite", action="store_true", help="原地覆盖输入文件")
    args = ap.parse_args()
    try:
        dst = brush(args.src, args.output, title=args.title,
                    keep_title=args.keep_title, overwrite=args.overwrite)
    except PermissionError as e:
        print("ERROR: 文件被占用（如 WPS/Word 已打开），请关闭后重试: %s" % e, file=sys.stderr)
        sys.exit(3)
    ok, lines = verify_docx(dst)
    print("BRUSHED %s" % dst)
    print("\n".join(lines))
    if not ok:
        sys.exit(1)


if __name__ == "__main__":
    main()
