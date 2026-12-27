"""只读提取目录中所有 Word 交底书的文本、表格与图片，并输出图片 MD5。

用法:
    "$TENCENT_DOCX_PYTHON" extract_docx.py <源目录> <分析输出目录>
"""
import glob
import hashlib
import os
import sys
import urllib.request
from pathlib import Path

from tencent_docx import Document
from tencent_docx.table import Table


def extract_one(src: Path, txt_dir: Path, img_dir: Path):
    doc = Document(str(src))
    lines = []
    for b in doc.iter_inner_content():
        if isinstance(b, Table):
            lines.append("[TABLE]")
            for r in b.rows:
                lines.append(" | ".join(c.text.replace("\n", " / ") for c in r.cells))
            lines.append("[/TABLE]")
        else:
            t = getattr(b, "text", "").strip()
            if t:
                lines.append(t)
    txt = "\n".join(lines)
    stem = src.stem
    (txt_dir / (stem + ".txt")).write_text(txt, encoding="utf-8")

    img_hashes = []
    try:
        imgs = doc.call_tool("doc_get_images")["images"]
    except Exception:
        imgs = []
    for i, im in enumerate(imgs, 1):
        dst = img_dir / (stem + "_fig%d.png" % i)
        try:
            urllib.request.urlretrieve(im["image_url"], str(dst))
            h = hashlib.md5(dst.read_bytes()).hexdigest()
            img_hashes.append((dst.name, h))
        except Exception as exc:
            img_hashes.append((im.get("image_id", str(i)), "ERR:%s" % exc))
    doc.close()
    print("%s | chars=%d | tables=%d | images=%d" % (src.name, len(txt), txt.count("[TABLE]"), len(imgs)))
    for name, h in img_hashes:
        print("  IMG %s %s" % (name, h))
    return img_hashes


def main():
    if len(sys.argv) < 3:
        print("Usage: extract_docx.py <src_dir> <out_dir>", file=sys.stderr)
        sys.exit(2)
    src_dir, out_dir = Path(sys.argv[1]), Path(sys.argv[2])
    txt_dir, img_dir = out_dir / "extract", out_dir / "img"
    txt_dir.mkdir(parents=True, exist_ok=True)
    img_dir.mkdir(parents=True, exist_ok=True)
    files = sorted(glob.glob(str(src_dir / "*.docx")))
    if not files:
        print("No .docx found in", src_dir, file=sys.stderr)
        sys.exit(1)
    all_hashes = {}
    for f in files:
        for name, h in extract_one(Path(f), txt_dir, img_dir):
            all_hashes.setdefault(h, []).append(name)
    print("\n== Duplicate images across documents ==")
    for h, names in all_hashes.items():
        if h.startswith("ERR:") or len(names) < 2:
            continue
        print(h, "->", ", ".join(names))


if __name__ == "__main__":
    main()
