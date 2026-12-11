# -*- coding: utf-8 -*-
"""把生成后的点/线/区图元渲染成 PNG 预览（与 MapGIS 输出同源）。"""
from __future__ import annotations

import os
from PIL import Image, ImageDraw, ImageFont

from . import chart as CH

FONT_PATHS = [
    r"C:\Windows\Fonts\simhei.ttf",
    r"C:\Windows\Fonts\msyh.ttc",
    r"C:\Windows\Fonts\simsun.ttc",
]


def _font(size):
    size = max(8, int(size))
    for p in FONT_PATHS:
        if os.path.exists(p):
            try:
                return ImageFont.truetype(p, size)
            except Exception:
                pass
    return ImageFont.load_default()


def _wrap(text, max_chars):
    text = str(text or "").replace("\r", "")
    if not text:
        return []
    out, cur = [], ""
    for ch in text:
        cur += ch
        if len(cur) >= max_chars:
            out.append(cur)
            cur = ""
    if cur:
        out.append(cur)
    return out


def render(data: dict, scale=2.2, margin=28, template_dir=None):
    builder = CH.ChartBuilder(template_dir)
    notes, lines, regions = builder.build(data)
    ext = CH.extent_of(notes, lines, regions)
    x0, y0, x1, y1 = ext
    w = int((x1 - x0) * scale) + 2 * margin
    h = int((y1 - y0) * scale) + 2 * margin
    w = max(w, 600)
    h = max(h, 800)
    img = Image.new("RGB", (w, h), "white")
    dr = ImageDraw.Draw(img)

    def T(p):
        x, y = p
        return (int(margin + (x - x0) * scale),
                int(margin + (y1 - y) * scale))

    # 区：只画轮廓（与 MapGIS 输出一致，不填花纹）
    for rg in regions:
        pts = [T(p) for p in rg.pts]
        dr.line(pts, fill=(60, 60, 60), width=1)

    for ln in lines:
        pts = [T(p) for p in ln.pts]
        if len(pts) >= 2:
            dr.line(pts, fill=(25, 25, 25), width=1 if ln.width < 0.3 else 2)

    for n in notes:
        text = str(n.text or "").replace("\x00", "").strip()
        if not text:
            continue
        px, py = T((n.x, n.y))
        # 严格按 MapGIS 规则逐字绘制：字高=字号，字步进=(字宽+字距)。
        # 绝不整串交给字体排版——字体自然字宽 ≠ MapGIS 字宽，长串会累积偏移，
        # 这正是"文本跑偏/间隔忽大忽小"的根源。
        size = max(5, int(round((n.h or 3.0) * scale)))
        fnt = _font(size)
        # 字步进严格按 MapGIS 字宽（+字距）：数字列字宽小于字高时，字符应
        # 紧凑排列；不能用 max(size,...) 强行拉成字高，否则数字被拉散。
        step = max(2, int(round(((n.w or n.h or 3.0) + (n.track or 0)) * scale)))
        if getattr(n, "is_layout", False):
            # 多排版面：每一行一律左对齐（从版面左缘 x=147 起排），
            # 垂直方向顶对齐（首行基线 = 注记 y）。用户 2026-12-06：
            # 岩性描述的每一行都要左对齐，不要居中。
            step_w = max((n.w or n.h or 3.0) + (n.track or 0), 0.8)
            box_w = int(max(8.0, n.layout_w or 86) * scale)
            # 与 chart._rows() 用同一规则（右端预留 4mm），否则预览里
            # 每行比 MapGIS 多排字，文字会顶到描述列右边界。
            max_chars = max(4, int((box_w - 4.0 * scale) /
                                   max(step_w * scale, 1)))
            rows = _wrap(text, max_chars)
            gap = max(2, int((n.line_gap or 1.2) * scale))
            line_h = size + gap
            top = py - size
            for i, row in enumerate(rows):
                cx = px
                yy = top + i * line_h
                for ch in row:
                    dr.text((cx, yy), ch, font=fnt, fill=(15, 15, 15))
                    cx += step
        elif getattr(n, "vertical", False):
            # 竖排：字沿 Y 方向从上到下逐字排列。
            step_v = max(size, int(round(((n.w or n.h or 3.0) + (n.track or 0.2)) * scale)))
            for j, ch in enumerate(text):
                dr.text((px, py + j * step_v), ch, font=fnt, fill=(15, 15, 15))
        else:
            cx = px
            # ASCII 按 MapGIS 半宽推进（与 mgis_text_width 一致），
            # 否则标题里的 "ZK301" 等字母数字按全宽画会越出右边界。
            from .prims import is_fullwidth
            wpx = max(1, int(round((n.w or n.h or 3.0) * scale)))
            trk_px = (n.track or 0) * scale
            for i, ch in enumerate(text):
                dr.text((cx, py - size), ch, font=fnt, fill=(15, 15, 15))
                cx += (wpx if is_fullwidth(ch) else max(1, wpx / 2.0))
                if i < len(text) - 1:
                    cx += trk_px
    return img


def save_preview(data: dict, path: str, scale=2.2, template_dir=None):
    img = render(data, scale=scale, template_dir=template_dir)
    img.save(path)
    return path
