# -*- coding: utf-8 -*-
"""交底书附图绘制：结构类为无箭头组成关系总线图，方法类为带箭头竖向流程图。

作为模块：from draw_figures import draw_units, draw_flow
作为命令行：draw_figures.py <spec.json> <out.png>
  spec.json: {"kind":"units"|"flow", "title":"...", "layers":[[...],[...]]} 或 {"kind":"flow","title":"...","steps":[...]}
"""
import json
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

FONT = "C:/Windows/Fonts/simhei.ttf"


def _font(size):
    return ImageFont.truetype(FONT, size)


def _wrap(d, text, font, max_w):
    lines, cur = [], ""
    for ch in text:
        if ch == "\n":
            lines.append(cur)
            cur = ""
            continue
        if d.textlength(cur + ch, font=font) <= max_w:
            cur += ch
        else:
            lines.append(cur)
            cur = ch
    if cur:
        lines.append(cur)
    return lines


def _box(d, x, y, w, h, lines, font, size):
    d.rectangle([x, y, x + w, y + h], outline="black", width=3, fill="white")
    lh = size + 10
    total = len(lines) * lh
    ty = y + (h - total) / 2
    for ln in lines:
        tw = d.textlength(ln, font=font)
        d.text((x + (w - tw) / 2, ty), ln, fill="black", font=font)
        ty += lh


def _arrow(d, x1, y1, x2, y2):
    d.line([x1, y1, x2, y2], fill="black", width=3)
    if x1 == x2:
        dy = 1 if y2 > y1 else -1
        d.polygon([(x2, y2), (x2 - 3, y2 - 12 * dy), (x2 + 3, y2 - 12 * dy)], fill="black")
    else:
        dx = 1 if x2 > x1 else -1
        d.polygon([(x2, y2), (x2 - 12 * dx, y2 - 4), (x2 - 12 * dx, y2 + 4)], fill="black")


def _title(d, W, title):
    f = _font(28)
    tw = d.textlength(title, font=f)
    d.text(((W - tw) / 2, 18), title, fill="black", font=f)


def draw_units(title, layers, out, width=1200):
    """组成关系图（无箭头）：layers[0] 为整体框，其余为部件框。返回路径字符串。"""
    f_root, f_box = _font(23), _font(21)
    top, box_h, gap_y = 86, 88, 24
    margin_l, margin_r, rail_off = 56, 50, 30
    items = [t for layer in layers[1:] for t in layer]
    n = len(items)
    cols = 2 if n > 1 else 1
    rows = (n + cols - 1) // cols
    gap_x = 70
    box_w = (width - margin_l - margin_r - rail_off * cols - gap_x * (cols - 1)) / cols
    root_w, root_h = min(700, width - 120), 74
    y_root = top
    y_first = y_root + root_h + 46
    H = y_first + rows * box_h + (rows - 1) * gap_y + 46
    img = Image.new("RGB", (width, H), "white")
    d = ImageDraw.Draw(img)
    _title(d, width, title)
    rx = (width - root_w) / 2
    rlines = _wrap(d, layers[0][0], f_root, root_w - 24)[:2]
    _box(d, rx, y_root, root_w, root_h, rlines, f_root, 23)
    y_bus = y_root + root_h + 22
    d.line([width / 2, y_root + root_h, width / 2, y_bus], fill="black", width=3)
    col_x = [margin_l + rail_off + c * (box_w + gap_x) for c in range(cols)]
    rails = [col_x[c] - rail_off + 8 for c in range(cols)]
    d.line([rails[0], y_bus, rails[-1], y_bus], fill="black", width=3)
    last_cy = {}
    for i, txt in enumerate(items):
        r, c = divmod(i, cols)
        x = col_x[c]
        y = y_first + r * (box_h + gap_y)
        lines = _wrap(d, txt, f_box, box_w - 24)[:3]
        _box(d, x, y, box_w, box_h, lines, f_box, 21)
        cy = y + box_h / 2
        rail_x = rails[0] if c == 0 else rails[-1]
        d.line([rail_x, cy, x, cy], fill="black", width=3)
        last_cy[c] = cy
    for c in range(cols):
        rail_x = rails[0] if c == 0 else rails[-1]
        d.line([rail_x, y_bus, rail_x, last_cy.get(c, y_bus)], fill="black", width=3)
    img.save(out)
    return str(out)


def draw_flow(title, steps, out, width=1200):
    """方法流程图：竖排步骤框 + 向下箭头。steps = ["S1 ...", ...]"""
    f_box = _font(22)
    gap_y, top, box_h = 40, 86, 74
    H = top + len(steps) * box_h + (len(steps) - 1) * gap_y + 40
    img = Image.new("RGB", (width, H), "white")
    d = ImageDraw.Draw(img)
    _title(d, width, title)
    x, w = 90, width - 180
    for i, txt in enumerate(steps):
        y = top + i * (box_h + gap_y)
        lines = _wrap(d, txt, f_box, w - 30)[:2]
        _box(d, x, y, w, box_h, lines, f_box, 22)
        if i < len(steps) - 1:
            _arrow(d, width / 2, y + box_h + 4, width / 2, y + box_h + gap_y - 6)
    img.save(out)
    return str(out)


def render(spec, out):
    if spec["kind"] in ("units", "layers"):
        return draw_units(spec["title"], spec["layers"], out)
    return draw_flow(spec["title"], spec["steps"], out)


if __name__ == "__main__":
    spec = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
    print(render(spec, sys.argv[2]))
