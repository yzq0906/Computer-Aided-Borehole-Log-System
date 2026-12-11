# -*- coding: utf-8 -*-
"""以 ZK502 柱状图为版式模板，把表格数据生成点/线/区图元。

模板static图元（图框、表头、图签、辅助表）原样保留；
随数据变化的部分（回次行、分层花纹、样品、水位曲线、区）按数据重建。
"""
from __future__ import annotations

import copy
import math
import os
from dataclasses import dataclass

from . import mapgis as MG

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_TEMPLATE = os.path.join(HERE, "template", "ZK502")
PAGE_H = 600.0          # 图面坐标翻转基准（MapGIS Y 向上）
MM_PER_M = 10.0         # 1:100 → 1 m = 10 mm

# 只保留真正的版式骨架：表头/图框注记 + 图签注记。
# 275~309 是 ZK502 自己的底部表格文字，必须丢掉，由数据动态重建。
# 269 是模板里 ZK502 自己的“泥球”结构注记，不能当成静态文字保留
NOTE_STATIC = (set(range(1, 61)) | set(range(247, 275))) - {269}
# 1~34 是图框/表头网格，98~110 是图签表格；35~97、1126~1148 全都是
# ZK502 自己的数据线（回次线/分层线/样品线/水位曲线），绝不保留。
LINE_STATIC = list(range(1, 35)) + list(range(98, 111))
TITLE_IDX, SCALE_IDX = 60, 59
DESC_STYLE_IDX = [65, 70, 75]

MATERIAL = {0: "无", 1: "水泥", 2: "泥球", 3: "木塞", 4: "其它"}

# 表头废弃模板注记（索引 18~58），改由下面的列宽居中表重新生成
HEADER_REBUILD = set(range(18, 59))

# (列中心 x, 基线 y, 文字, 字高mm) —— y 为模板坐标（负值向下）
HEADER_ITEMS = [
    (25, 32.5, "回次", 3.0),
    (35, 33.5, "回次进尺", 2.6), (35, 27.0, "自 至", 2.6),
    (55, 27.0, "进尺", 2.8), (55, 1.4, "(米)", 2.4),
    (65, 27.0, "岩矿心长", 2.6), (65, 1.4, "(米)", 2.4),
    (75, 27.0, "回次采取率", 2.6), (75, 1.4, "(%)", 2.4),
    (85, 27.0, "分层采取率", 2.6), (85, 1.4, "(%)", 2.4),
    (95, 27.0, "分层厚度", 2.6), (95, 1.4, "(米)", 2.4),
    (105, 27.0, "换层深度", 2.6), (105, 1.4, "(米)", 2.4),
    (115, 25.0, "层位", 2.8),
    (133, 30.0, "柱状图", 3.0), (133, 4.5, "1:100", 3.0),
    (188, 18.1, "岩性描述", 3.2),
    (270, 33.0, "采样情况", 3.0),
    (245, 25.6, "样品编号", 2.6), (255, 25.6, "分析编号", 2.6),
    (265, 22.7, "采样位置", 2.6), (265, 7.0, "自 至", 2.6),
    (285, 16.5, "样长", 2.8),
    (295, 28.0, "岩矿心长", 2.6), (305, 28.2, "采取率", 2.8),
    (305, 2.4, "(%)", 2.4),
    (340, 33.0, "分析结果", 3.0),
    (335, 26.6, "分析编号", 2.6), (365, 25.0, "单次值", 2.6),
    (380, 36.8, "动水位变化曲线", 2.6),
    (400, 34.2, "备注", 3.0),
    (10, 33.9, "钻孔结构", 2.8), (10, 23.9, "及", 2.8),
    (10, 13.8, "封孔方法", 2.8), (10, 4.3, "（毫米）", 2.4),
    (240, 37.5, "标志面与", 2.4), (240, 33.5, "岩心轴夹角", 2.4),
]


def _flip(pt):
    return (float(pt[0]), PAGE_H + float(pt[1]))


def _fmt(v, digits=2):
    if v is None or v == "":
        return ""
    if isinstance(v, float):
        if abs(v - round(v)) < 1e-9:
            return str(int(round(v)))
        return ("%.*f" % (digits, v)).rstrip("0").rstrip(".")
    return str(v)


def _fmt2(v):
    """固定两位小数：自/至/进尺/岩芯长/采取率/分层厚度/换层深度等。"""
    if v is None or v == "":
        return ""
    try:
        return "%.2f" % float(v)
    except (TypeError, ValueError):
        return str(v)


def _note(x, y, text, h=2.5, w=2.5, layer=1, font=1, layout=False):
    n = MG.MNote(float(x), float(y), str(text), float(h), float(w), int(layer))
    n.font_code = int(font)
    return n


def _cell_note(cx, y, text, h=2.5, col_w=9.5, layer=1, font=1):
    """数值在单元格内【水平】居中，字宽保持参考实图的满宽不缩字。

    ZK503.WT 实测：所有数值一律 2.5×2.5、字距 0；MapGIS 里 ASCII 记
    半宽，'92.00' 实际只占 6.25mm，列宽 9.5 完全够，无需把字宽压窄。
    以前用 len(s)*w（把 ASCII 当全角）误判越列，把字宽压成 1.5~2.38，
    导致“字体改不了”。现在按 mgis_text_width 的真实宽度居中，仅在
    真越出列宽时才等比缩字。
    """
    s = str(text)
    w = h                       # 满宽，不再按字符数压缩
    need = MG.mgis_text_width(s, h, w, 0.0)
    room = max(1.0, col_w - 0.4)
    if need > room > 0:
        k = room / need
        w = max(1.2, h * k)
        need = MG.mgis_text_width(s, h, w, 0.0)
    return _note(cx - need / 2.0, y, s, h, w, layer, font)


def _cell_center_note(cx, cy, text, h=2.5, col_w=9.5, layer=1, font=1,
                      size=None):
    """数值在单元格【正中央】：水平、垂直都居中。

    MapGIS 注记 y 是字底边，所以基线 = 格子中心 - 字高/2。
    size 可指定实际字高（默认 h）。
    """
    hh = float(size or h)
    n = _cell_note(cx, cy - hh / 2.0, text, hh, col_w, layer, font)
    return n


def _fit_left(x, x_max, y, text, h=3.5, w=3.5, layer=1, font=1):
    """从左端 x 起排字，字宽自适应到不超过 x_max。"""
    s = str(text)
    n = max(len(s), 1)
    ww = min(w, max(1.2, (x_max - x) / n))
    return _note(x, y, s, h, ww, layer, font)


def _line(pts, width=0.2, layer=1):
    return MG.MLine([_flip(p) for p in pts], int(layer), float(width))


def _region(pts, width=0.2, layer=1):
    return MG.MRegion([_flip(p) for p in pts], int(layer), float(width))


class ChartBuilder:
    def __init__(self, template_dir=None):
        self.tdir = template_dir or DEFAULT_TEMPLATE
        self.notes_tpl = {}
        self.lines_tpl = {}
        self.regions_tpl = []
        self._load()

    def _load(self):
        wt, _ = MG.read_back("wt", os.path.join(self.tdir, "ZK502.WT"))
        wl, _ = MG.read_back("wl", os.path.join(self.tdir, "ZK502.WL"))
        wp, _ = MG.read_back("wp", os.path.join(self.tdir, "ZK502.WP"))
        self.notes_tpl = {i + 1: n[0] for i, n in enumerate(wt)}
        self.lines_tpl = {i + 1: e[0] for i, e in enumerate(wl)}
        self.regions_tpl = [e[0] for e in wp]

    # ---------------------------------------------------------------- 模板分类
    @staticmethod
    def _bbox(pts):
        xs = [p[0] for p in pts]
        ys = [p[1] for p in pts]
        return min(xs), min(ys), max(xs), max(ys)

    def _pattern_templates(self):
        """从模板里取出岩性花纹 / 钻孔结构花纹，按层段归类。"""
        lith, struct = [], []
        for idx in range(111, 1126):
            ln = self.lines_tpl.get(idx)
            if ln is None:
                continue
            x0, y0, x1, y1 = self._bbox(ln.pts)
            cx = (x0 + x1) / 2
            if 123 <= cx <= 143:
                lith.append(ln)
            elif 3 <= cx <= 17:
                struct.append(ln)
        layers = []
        for i, rg in enumerate(self.regions_tpl[:3]):
            layers.append((self._bbox(rg.pts), i))
        return lith, struct, layers

    def _scale_pattern(self, lines, src_box, dst_box):
        sx0, sy0, sx1, sy1 = src_box
        dx0, dy0, dx1, dy1 = dst_box
        sy = max(sy1 - sy0, 1e-6)
        dy = dy1 - dy0
        out = []
        for ln in lines:
            pts = []
            for x, y in ln.pts:
                if y < sy0 - 1e-6 or y > sy1 + 1e-6:
                    continue
                pts.append((x, dy0 + (y - sy0) * dy / sy))
            if len(pts) >= 2:
                out.append(MG.MLine([_flip(p) for p in pts], ln.layer, ln.width))
        return out

    # ---------------------------------------------------------------- 主生成
    def build(self, data: dict):
        notes, lines, regions = [], [], []
        h = data["header"]
        # 比例尺自定义：1:N → 图上 1 米 = 1000/N 毫米（1:100 即 10mm/m）。
        # 局部同名变量让下面所有深度换算自动跟随用户设置的比例尺。
        scale_den = _num(h.get("scale_den")) or 100.0
        MM_PER_M = 1000.0 / max(1.0, float(scale_den))
        h["scale"] = "1:%d" % int(round(scale_den))
        runs = data.get("runs", [])
        layers = data.get("layers", [])
        samples = data.get("samples", [])
        structs = data.get("structure", [])
        survey = data.get("survey", [])
        checks = data.get("depth_check", [])
        waters = data.get("water", [])
        end_depth = max([r.get("end", 0) or 0 for r in runs] or
                        [h.get("fig_to") or 0])
        # 模板图框只画到 52.6 m。数据更深时按孔深延长图框，并把底部图签/
        # 辅助表格整体下移到图框底部，避免它们浮在柱状图中间。
        body_bottom = -max(float(end_depth or 0) * MM_PER_M, 526.0)
        shift_y = body_bottom + 526.0  # <= 0

        def adapt_point(p):
            x, y = float(p[0]), float(p[1])
            if y <= -525.9:
                y += shift_y
            return (x, y)

        def adapt_line(ln):
            pts = [list(p) for p in ln.pts]
            ys = [p[1] for p in pts]
            if min(ys) <= -525.9 and max(ys) >= 0.0 and len(pts) == 2:
                # 贯穿柱体的竖线：延长到实际孔深
                for p in pts:
                    if p[1] <= -525.9:
                        p[1] = body_bottom
            elif max(ys) <= -525.9:
                pts = [list(adapt_point(p)) for p in pts]
            return MG.MLine([_flip(p) for p in pts], ln.layer, ln.width)

        # ---- 静态注记（图框、表头、辅助表标题、图签）
        text_overrides = {
            TITLE_IDX: "%s%s钻孔柱状图" % (h.get("mine", ""), h.get("hole", "")),
            SCALE_IDX: "比例尺 %s" % h.get("scale", "1:100"),
            2: h.get("open_date", ""), 4: h.get("end_date", ""),
            6: "%s米" % _fmt2(end_depth),
            8: h.get("azimuth", ""), 10: h.get("dip", ""),
            13: "%s米" % _fmt2(h.get("x")), 15: "%s米" % _fmt2(h.get("y")),
            17: "%s米" % _fmt2(h.get("z")),
            21: h.get("scale", "1:100"),
        }
        sign = data.get("sign", {})
        title = text_overrides[TITLE_IDX]
        sign_overrides = {
            247: sign.get("单位", ""), 248: title,
            254: sign.get("拟编", ""), 255: sign.get("审核", ""),
            256: (sign.get("微机制图") or sign.get("制图", "")),
            257: sign.get("总工程师", ""),
            258: sign.get("法定代表人", ""),
            264: sign.get("图号", h.get("fig_no", "")),
            265: sign.get("顺序号", h.get("order_no", "")),
            266: h.get("scale", "1:100"),
            267: sign.get("日期", ""), 268: sign.get("资料来源", ""),
        }
        text_overrides.update(sign_overrides)
        # 参考图签里短标签靠“文字内空格 + 小字距”撑开，模板本身只有字距、
        # 没有空格；照搬字距后视觉间隔仍偏小。这里补回参考图的显式空格，
        # 不改动用户模板里的字段名称与取值。
        sign_spaced_text = {
            249: "拟   编", 250: "审   核",
            259: "图   号", 260: "顺 序 号",
            261: "比 例 尺", 262: "日   期",
        }
        text_overrides.update(sign_spaced_text)
        # 孔口信息：坐标照原 ZK502 模板与 ZK503 实图——
        #   开孔/终孔日期、终孔深度：标签 x=19.5，数值 x=41.2，三排上下对齐；
        #   开孔方位角 154.8/201.7；开孔倾角 234.9/258.8；
        #   孔口座标标签 x=341.1；X/Y/H 标签 x=363.3，数值 x=371.0（紧邻）。
        info_x = {}
        INFO_LABEL_X = 19.5
        INFO_VALUE_X = 41.2
        for lab, val in ((1, 2), (3, 4), (5, 6)):
            info_x[lab] = INFO_LABEL_X
            info_x[val] = INFO_VALUE_X
        info_x[7], info_x[8] = 154.8, 201.7
        info_x[9], info_x[10] = 234.9, 258.8
        info_x[11] = 341.1
        for lab, val in ((12, 13), (14, 15), (16, 17)):
            info_x[lab] = 363.3
            info_x[val] = 371.0

        # 图签框：x 330~410，列界 348/370/388；值格必须落在框内且不越界。
        # (x0, x1)：值格左右边界；保留参考字距，超宽时整体等比缩字并格内居中。
        SIGN_BOX = {247: (332, 408), 248: (332, 408),
                    254: (350, 368), 255: (350, 368), 256: (350, 368),
                    257: (350, 368), 258: (350, 368),
                    264: (390, 408), 265: (390, 408), 266: (390, 408),
                    267: (390, 408), 268: (390, 408)}
        # 图签标签格左右界：超宽时保持左端起点、等比缩字，不越出本列。
        SIGN_LABEL_BOX = {249: (330, 348), 250: (330, 348), 251: (330, 348),
                          252: (330, 348), 253: (330, 348),
                          259: (370, 388), 260: (370, 388), 261: (370, 388),
                          262: (370, 388), 263: (370, 388)}
        # 图签字体参数：照 E:\图签\图签.WT（Section 从成图导出）实测逐项设置：
        #   单位名 3.5×3.5/隔2；标题 4.0×3.6/隔0/字体3；
        #   左标签 3.5×3.5/隔1；人名 3.5×3.5/隔3；
        #   右标签(图号/日期/资料来源)隔1、(顺序号/比例尺)隔0.5；
        #   图号/顺序号/比例尺值 3.2×3.0/隔0.3；日期 3.5×3.5/隔0.4；
        #   资料来源值 3.5×3.5/隔1。
        SIGN_PARAMS = {
            247: (3.5, 3.5, 2.0, 1), 248: (4.0, 3.6, 0.0, 3),
            249: (3.5, 3.5, 1.0, 1), 250: (3.5, 3.5, 1.0, 1),
            251: (3.5, 3.5, 1.0, 1), 252: (3.5, 3.5, 1.0, 1),
            253: (3.5, 3.5, 1.0, 1),
            254: (3.5, 3.5, 3.0, 1), 255: (3.5, 3.5, 3.0, 1),
            256: (3.5, 3.5, 3.0, 1), 257: (3.5, 3.5, 3.0, 1),
            258: (3.5, 3.5, 3.0, 1),
            259: (3.5, 3.5, 1.0, 1), 260: (3.5, 3.5, 0.5, 1),
            261: (3.5, 3.5, 0.5, 1), 262: (3.5, 3.5, 1.0, 1),
            263: (3.5, 3.5, 1.0, 1),
            264: (3.2, 3.0, 0.3, 1), 265: (3.2, 3.0, 0.3, 1),
            266: (3.2, 3.0, 0.3, 1), 267: (3.5, 3.5, 0.4, 1),
            268: (3.5, 3.5, 1.0, 1),
        }

        # 信息区沿用模板字距；数值超宽时先清字距，再按 MapGIS 真实字宽
        # （ASCII 记半宽，用 mgis_text_width 计算）等比收字，保证数字串
        # 完整落在格内不越框，也避免把正常长度的日期/坐标拉得过散。
        INFO_ROOM = {2: 118.0, 4: 118.0, 6: 118.0,
                     8: 240.0, 10: 330.0,
                     13: 409.0, 15: 409.0, 17: 409.0}
        for idx in sorted(NOTE_STATIC):
            tpl = self.notes_tpl.get(idx)
            if tpl is None:
                continue
            n = copy.deepcopy(tpl)
            n.text = text_overrides.get(idx, tpl.text)
            if idx in info_x:
                n.x = info_x[idx]
                if idx in INFO_ROOM:
                    room = INFO_ROOM[idx] - n.x
                    s = str(n.text)
                    need = MG.mgis_text_width(s, n.h or 3.5, n.w, n.track or 0.0)
                    if need > room > 0 and s:
                        n.track = 0.0
                        need = MG.mgis_text_width(s, n.h or 3.5, n.w, 0.0)
                        if need > room:
                            k = max(0.3, room / need)
                            n.w = max(1.6, n.w * k)
                            n.h = max(2.0, n.h * k)
                            need = room
                    n.ext = need
            if idx == TITLE_IDX:
                # 标题点参数（照点参数表/ZK503 实图）：15×15、字距 0。
                # 仅当文字超长（>336mm，即超过 22 字）才等比缩小防越框。
                s = str(n.text)
                n.h = n.w = 15.0
                n.track = 0.0
                need = len(s) * (n.w + (n.track or 0.0))
                if need > 336.0 and need > 0:
                    k = 336.0 / need
                    n.w = max(4.0, n.w * k)
                    n.h = max(4.0, n.h * k)
            if idx == SCALE_IDX:
                # 比例尺点参数（照点参数表）：4.5×4.5、字距 1。
                n.h = n.w = 4.5
                n.track = 1.0
            if idx in SIGN_PARAMS:
                # 图签字体：照参考图签.Section 导出参数逐项设置（字距不再清零）。
                hh, ww, trk, fcode = SIGN_PARAMS[idx]
                n.h, n.w, n.track, n.font_code = hh, ww, trk, fcode
            if idx in SIGN_BOX:
                # 图签值格：保留参考字距；按 MapGIS 真实宽度（ASCII 半宽）
                # 判断，超宽时字高/字宽/字距整体等比收缩并格内居中，保证
                # 日期/比例尺/姓名/标题既不越框，也不被拉散或挤成一团。
                x0, x1 = SIGN_BOX[idx]
                s = str(n.text)
                box_w = x1 - x0 - 2.0
                need = MG.mgis_text_width(s, n.h, n.w, n.track or 0.0)
                if need > box_w and need > 0:
                    k = max(0.25, box_w / need)
                    n.w = max(1.4, n.w * k)
                    n.h = max(1.8, n.h * k)
                    n.track = (n.track or 0.0) * k
                    need = MG.mgis_text_width(s, n.h, n.w, n.track or 0.0)
                n.x = x0 + 1.0 + max(0.0, box_w - need) / 2.0
                n.ext = need
            if idx in SIGN_LABEL_BOX:
                # 标签格：照参考图签，文字左端离格线 1.4mm（模板原值 2.2mm
                # 偏大）；按实际起点算可用宽度，超宽才等比收缩，保留参考字号。
                x0, x1 = SIGN_LABEL_BOX[idx]
                n.x = x0 + 1.4
                s = str(n.text)
                room = x1 - n.x - 0.3
                need = MG.mgis_text_width(s, n.h, n.w, n.track or 0.0)
                if need > room and need > 0:
                    k = max(0.25, room / need)
                    n.w = max(1.4, n.w * k)
                    n.h = max(1.8, n.h * k)
                    n.track = (n.track or 0.0) * k
                n.ext = MG.mgis_text_width(s, n.h, n.w, n.track or 0.0)
            # 表头单位注记 (%) /(米) 原模板 y 仅 1.4~2.4mm、字高 3.5mm，
            # Section 里按字顶/中心解释时会被 y=0 的表顶横线切过。上抬 3mm，
            # 无论按基线/中心/字顶渲染都完整落在横线之上。
            _unit = str(n.text or "").strip()
            if _unit in ("(%)", "(米)") and n.y <= 3.0:
                n.y += 3.0
            # 表头/图签沿用模板原始坐标与竖排/字距参数；信息栏 y 都在图顶
            # (正值)，不触发 adapt_point 的底部下移，只需翻到 MapGIS 正区间。
            n.x, n.y = _flip(adapt_point((n.x, n.y)))
            notes.append(n)

        # ---- 回次行注记（数值统一两位小数，按列宽居中，避免 decimal 挤列）
        r_cols = [(25.0, "no", 9.0), (35.0, "start", 9.0),
                  (45.0, "end", 9.0), (55.0, "advance", 9.0),
                  (65.0, "core", 9.0), (75.0, "recovery", 9.0)]
        style = self.notes_tpl[104]
        prev_end = 0.0
        for run in runs:
            end = float(run.get("end", 0) or 0)
            # 照 ZK503 实图：回次数值基线压在本回次【底界横线】上
            # （参考 '1/0.00/0.50/0.46/92.00' 的 y 全为 -5.0，即 0.5m 线）。
            line_y = PAGE_H - end * MM_PER_M
            for cx, key, cw in r_cols:
                v = (_fmt2(run.get(key)) if key != "no" else _fmt(run.get(key)))
                notes.append(_cell_note(cx, line_y, v, style.h, cw,
                                        style.layer, style.font_code))
            prev_end = end

        # ---- 分层：分层采取率 / 厚度 / 换层深度 / 层位 + 岩性描述
        l_cols = [(85.0, "recovery", 9.0), (95.0, "thickness", 9.0),
                  (105.0, "boundary", 9.0), (115.0, "no", 9.0)]
        style = self.notes_tpl[61]
        desc_edge = {}    # 层底深度(m) -> 描述列内横线深度(mm)，写不下时错位到块底之下
        if layers:
            prev = 0.0
            prev_edge = 0.0       # 上一层描述列横线（错位后）的深度 mm
            bounds = [float(l.get("boundary") or 0) for l in layers]
            for i, ly in enumerate(layers):
                b = bounds[i]
                # 分层采取率/厚度/换层深度/层位：照 ZK503 实图，字基线压在
                # 本层【底界线】上（参考 0.5m→y-5.0、3.0m→-30.0、95.3m→-953.0）。
                line_y = PAGE_H - b * MM_PER_M
                for cx, key, cw in l_cols:
                    v = (_fmt2(ly.get(key)) if key != "no" else _fmt(ly.get(key)))
                    notes.append(_cell_note(cx, line_y, v, style.h, cw,
                                            style.layer, style.font_code))
                # 描述：按 ZK503 字参 3.0×3.0 / 字距0.2 / 版面宽80 排版。
                # 层内放得下 → 宽松行距并垂直居中；写不下 → 保持字号、收
                # 紧行距，文字顺延到下层空间，描述列横线错位到文字块底
                # 之下，用一根斜线把前段分层线连到错位横线（用户参考图）。
                st = copy.deepcopy(self.notes_tpl[DESC_STYLE_IDX[i % len(DESC_STYLE_IDX)]])
                desc = str(ly.get("desc") or "")
                # 描述文字起点右移到 149.5mm：写不下时的 70° 斜线从 x=146
                # 起、水平投影一般 <3mm，落在 x≈148~149，文字从 149.5 起排
                # 就不会被斜线穿过；列宽相应收到 77.5mm，右缘仍为 227mm。
                col_w = 77.5                     # 右缘 227mm 不变
                desc_x = 149.5
                ch_h, ch_trk = 3.0, 0.2          # 模板/ZK503 字高、字距
                pad_top = 0.3                    # 首行距层顶
                layer_top_d = prev * MM_PER_M          # 层顶深度 mm
                line_d = b * MM_PER_M                  # 本层界线深度 mm
                room = max(2.0, line_d - layer_top_d)

                def _rows(h):
                    # 每行右端预留 4mm 安全边距：之前按版面满宽排字，
                    # 字形右缘会贴到 230mm 右边界（看上去“越了一点”）。
                    mc = max(4, int((col_w - 4.0) / (h + ch_trk)))
                    return max(1, math.ceil(len(desc) / mc)) if desc else 1

                # 首选宽松行距 3.0（厚层同 ZK503）；放不下改紧凑 0.5
                lg = 3.0
                n_rows = _rows(ch_h)
                block_h = (n_rows - 1) * (ch_h + lg) + ch_h
                # 层内要留出上下各 ≥2mm 净空，不能只留 0.5mm 贴线。
                fits = (not desc) or (block_h <= room - 4.0)
                if not fits:
                    lg = 0.5
                    block_h = (n_rows - 1) * (ch_h + lg) + ch_h

                if fits:
                    # 层内放得下：在本层区带内垂直居中（fits 已保证上下≥2mm）
                    start_d = layer_top_d + pad_top + max(
                        0.0, (room - block_h) / 2.0 - pad_top)
                else:
                    # 写不下：从层顶起排，且与上一层错位横线留 2mm 净空
                    start_d = max(layer_top_d + pad_top, prev_edge + 2.0)

                # 兜底：块底不越过图框底（极深孔末层）；此时才等比缩字
                frame_d = max(line_d, float(end_depth or 0) * MM_PER_M)
                if start_d + block_h > frame_d - 3.0 and n_rows > 1:
                    k = max(0.4, (frame_d - 3.0 - start_d) / block_h)
                    ch_h = max(1.6, ch_h * k)
                    ch_trk = min(0.2, ch_h * 0.067)
                    n_rows = _rows(ch_h)
                    block_h = (n_rows - 1) * (ch_h + lg) + ch_h

                st.text = desc
                st.h = ch_h
                st.w = ch_h                        # 模板字宽=字高
                st.track = ch_trk
                st.x = desc_x                      # 列左端起排（避开斜线）
                st.y = PAGE_H - start_d - ch_h     # 首行文字顶 = start_d
                st.is_layout = True
                st.layout_w = col_w
                st.layout_h = block_h
                st.line_gap = lg
                notes.append(st)
                # 描述列横线：本层真实底界；若文字块越过底界，则错位到
                # 块底之下 1.2mm（不切末行），斜线连接由横线绘制段完成。
                d_edge = line_d
                if desc and start_d + block_h + 3.5 > line_d:
                    # 横线压到文字块底之下 3.5mm：字形下缘与横线之间留出
                    # 明显净空，避免看起来像“文字越线/压线”。
                    d_edge = start_d + block_h + 3.5
                desc_edge[b] = d_edge
                prev_edge = d_edge
                prev = b
            # 说明：不再输出"合计行"。原合计被画在终孔深度处，与最后一层的
            # 分层采取率/分层厚度/换层深度完全重合，出现"两个数值叠在一起"。

        # ---- 样品
        st_sample = self.notes_tpl[78]
        st_short = self.notes_tpl[79]
        st_in = self.notes_tpl[76]
        # 采样区列中心（由模板竖线 240/250/260/.../310、330/360/390 定出）。
        # 每个数值都放在所属格子的【正中央】：横向按格中心，纵向按采样段
        # 上、下横线之间的中点（基线 = 中点 - 字高/2）。
        SAMPLE_COLS = [
            (245.0, "no", st_sample, 9.5, False),
            (255.0, "analysis_no", st_short, 9.5, False),
            (265.0, "start", st_short, 9.5, True),
            (275.0, "end", st_short, 9.5, True),
            (285.0, "length", st_short, 9.5, True),
            (295.0, "core", st_short, 9.5, True),
            (305.0, "recovery", st_short, 9.5, True),
            (345.0, "analysis_no", st_short, 23.0, False),
            (375.0, "single_value", st_short, 14.0, True),
        ]
        for sp in samples:
            s0 = _num(sp.get("start"))
            s1 = _num(sp.get("end"))
            # 照 ZK503 实图：样品数值基线压在采样段【底界横线】上
            # （参考 KY1-2 y=-169.18、KY2-3 y=-564.30，与该样品"至"深度线重合）。
            dep_end = s1 if s1 is not None else (s0 or 0)
            line_y = PAGE_H - float(dep_end) * MM_PER_M
            # 柱状图内的样号标记：紧贴岩性描述左列线(x=147)的右侧，
            # 基线同样压在采样段底界横线上。
            if sp.get("no") not in (None, ""):
                s_no = _fmt(sp.get("no"))
                # ZK503 实测：样号标记 KY1-1 等一律 2.0×2.0 满宽、字距 0。
                # ASCII 按半宽算 'KY1-1' 仅 5.0mm，不越列，不再按字符数压字宽。
                hh = st_in.h or 2.0
                ww = hh
                need = MG.mgis_text_width(s_no, hh, ww, 0.0)
                if need > 8.0 and need > 0:
                    ww = max(1.0, hh * 8.0 / need)
                notes.append(_note(147.8, line_y, s_no, hh, ww,
                                   st_in.layer, st_in.font_code))
            for cx, key, st, cw, numeric in SAMPLE_COLS:
                if key == "analysis_no" and cx == 255.0:
                    # 采样情况里的“分析编号”：优先取单列，没有则用 sample 的分析编号
                    v = sp.get("analysis_no")
                else:
                    v = sp.get(key)
                if v in (None, ""):
                    continue
                s = _fmt2(v) if numeric else _fmt(v)
                notes.append(_cell_note(cx, line_y, s, st.h, cw,
                                        st.layer, st.font_code))

        # ---- 钻孔结构文字：只写孔径和封孔材料，不画任何花纹
        # 列边界 3.5~16.5，文字一律在【本段内部】居中，不压横线：
        #   孔径贴近段顶横线内侧，材料贴近段底横线内侧，二者之间留空隙。
        # 相邻结构段共用同一条边界横线，若沿用“压线”写法，上一段的材料
        # 会与下一段的孔径叠在同一条线上；放在段内可彻底避免重叠。
        for stt in structs:
            d0 = float(stt.get("start") or 0)
            d1 = float(stt.get("end") or d0)
            mat = MATERIAL.get(int(_num(stt.get("material")) or 0), "")
            seg_h = (d1 - d0) * MM_PER_M
            if seg_h <= 0:
                continue
            top_y = PAGE_H - d0 * MM_PER_M
            bot_y = PAGE_H - d1 * MM_PER_M
            # ZK503 实测孔径/材料 4.0×4.0；段高不足时等比缩小，
            # 使两段文字与上下横线各留 0.8mm、彼此之间至少留 1.6mm。
            hh = 4.0
            if mat and seg_h < 2 * hh + 3.2:
                hh = max(1.6, (seg_h - 3.2) / 2.0)
            elif not mat and seg_h < hh + 1.6:
                hh = max(1.6, seg_h - 1.6)
            if stt.get("diameter") is not None:
                # 基线 = 段顶横线下方 0.8mm 再下移一个字高（文字完整在段内）
                notes.append(_cell_note(10.0, top_y - 0.8 - hh,
                                        _fmt(stt["diameter"]), hh, 13.0, 1, 1))
            if mat and seg_h >= 5.0:
                # 材料基线 = 段底横线上方 0.8mm（文字完整在段内）
                notes.append(_cell_note(10.0, bot_y + 0.8, mat, hh, 13.0, 1, 1))

        # ---- 底部两张测量表：按实际次数补齐行数，所有文字居中
        # 全部使用"表格自身列边界"排版，不套任何成品图的绝对坐标。
        def _center_text(x0, x1, y, text, h=3.0, w=3.0, track=0.0,
                         vertical=False):
            """标题/表头：按 MapGIS 真实字宽居中，字高/字宽/字距保持参考值。

            ASCII 记半宽（mgis_text_width），所以 "JXY-2" 等不会按整宽拉散。
            只有实际越出格线时才等比收缩。vertical=True 时竖排。
            """
            s = str(text)
            if vertical:
                # 竖排（次序）：照 2表.MPJ，x 按“单字宽”在格内居中，而不是按
                # 两字+字距的总宽，否则整体左偏；y 由调用方给到距表头顶线
                # 约 0.9mm（MapGIS 竖排锚点是字顶，两字向下延展，不能与横排
                # 表头共用锚点，否则第二字压到下一行横线上）。
                n = _note(x0 + max(0.0, x1 - x0 - w) / 2.0,
                          PAGE_H + y + shift_y, s, h, w, 1, 1)
                n.track = track
                n.vertical = True
                return n
            need = MG.mgis_text_width(s, h, w, track)
            room = max(1.0, x1 - x0 - 0.8)
            if need > room and need > 0:
                k = room / need
                h, w, track = h * k, w * k, track * k
                need = MG.mgis_text_width(s, h, w, track)
            n = _note(x0 + max(0.0, x1 - x0 - need) / 2.0,
                      PAGE_H + y + shift_y, s, h, w, 1, 1)
            n.track = track
            n.vertical = False
            return n

        def _center_num(x0, x1, cy, text, h=3.0, w=3.0, track=0.0):
            """数值放在格子 (x0,x1)×(cy±行高/2) 的正中央。

            照 2表.MPJ 参考：数值 3.0×3.0、字距 0，MapGIS 的 ASCII 字宽
            本身就是半宽，不再人为压成窄体。MapGIS 注记 y 是字底边。
            """
            s = str(text)
            need = MG.mgis_text_width(s, h, w, track)
            room = max(1.0, x1 - x0 - 0.8)
            if need > room and need > 0:
                k = room / need
                h, w, track = h * k, w * k, track * k
                need = MG.mgis_text_width(s, h, w, track)
            n = _note(x0 + max(0.0, x1 - x0 - need) / 2.0,
                      PAGE_H + cy - h / 2.0 + shift_y, s, h, w, 1, 1)
            n.track = track
            return n

        def _center_parts(x0, x1, y, parts):
            """多段注记按组居中：每段保留自己的字距（如括号 0、正文 0.8）。"""
            widths = [MG.mgis_text_width(t, h, w, trk) for t, h, w, trk in parts]
            x = x0 + max(0.0, x1 - x0 - sum(widths)) / 2.0
            for (t, h, w, trk), need in zip(parts, widths):
                n = _note(x, PAGE_H + y + shift_y, t, h, w, 1, 1)
                n.track = trk
                notes.append(n)
                x += need

        def _grid(xs, y_top, y_head, n_rows):
            # 2表.MPJ 实测：两张测量表的所有网格线宽均为 0.1mm。
            y_bottom = y_head - n_rows * 6.0
            for x in xs:
                lines.append(_line([(x, y_top + shift_y),
                                    (x, y_bottom + shift_y)], 0.1))
            for y in (y_top, y_head, y_bottom) + tuple(
                    y_head - i * 6.0 for i in range(1, n_rows)):
                lines.append(_line([(xs[0], y + shift_y),
                                    (xs[-1], y + shift_y)], 0.1))
            return y_bottom

        # 钻孔弯曲度测量表：次序 / 测量孔深 / 方位角 / 倾角 / 备注
        # 列边界用模板真实竖线，数值在各格正中。
        sxs = [-6.42, 3.47, 17.61, 32.43, 47.66, 63.55]
        s_top, s_head, s_row = -558.92, -568.92, 6.0
        s_rows = max(len(survey), 1)
        _grid(sxs, s_top, s_head, s_rows)
        notes.append(_center_text(sxs[0], sxs[-1], s_top + 6.1,
                                  "钻孔弯曲度测量结果表", 4.0, 3.8, 2.0))
        # 2表.MPJ：括号字距 0、仪器说明正文 0.8，整体在表宽内居中。
        _center_parts(sxs[0], sxs[-1], s_top + 1.6, [
            ("（", 3.0, 3.0, 0.0),
            ("用JXY-2测斜仪测斜", 3.0, 3.0, 0.8),
            ("）", 3.0, 3.0, 0.0),
        ])
        # 表头字距照 2表.MPJ：次序竖排隔1.2、测量孔深0.4、
        # 方位角1.4、倾角0.8、备注0.8。
        survey_titles = ["次序", "测量孔深", "方位角", "倾角", "备注"]
        survey_tracks = [1.2, 0.4, 1.4, 0.8, 0.8]
        for j, title in enumerate(survey_titles):
            # 竖排“次序”锚点距表头顶线 0.9mm（2表.MPJ 实测）；横排仍 -4.5。
            ty = s_top - 0.9 if j == 0 else s_top - 4.5
            notes.append(_center_text(sxs[j], sxs[j + 1], ty,
                                      title, 3.0, 3.0, survey_tracks[j],
                                      vertical=(j == 0)))
        # 2表.MPJ 表头第二行单位：测量孔深(m)、方位角(度)、倾角(度)。
        survey_units = ["", "(m)", "(度)", "(度)", ""]
        for j, unit in enumerate(survey_units):
            if unit:
                notes.append(_center_text(sxs[j], sxs[j + 1], s_top - 8.6,
                                          unit, 3.0, 3.0, 0.4))
        for i, sv in enumerate(survey):
            # 行 i 的格子：上边界 s_head-i*row，下边界 s_head-(i+1)*row；
            # 中心 = s_head-(i+0.5)*row，数值注记按此中心居中。
            cy = s_head - (i + 0.5) * s_row
            vals = [str(i + 1), _fmt2(sv.get("depth")),
                    str(sv.get("azimuth", "")), str(sv.get("dip", "")),
                    str(sv.get("remark", ""))]
            for j, v in enumerate(vals):
                if v:
                    notes.append(_center_num(sxs[j], sxs[j + 1], cy, v))

        # 孔深丈量表：5 列 次序 / 深度 / 丈量孔深 / 记录孔深 / 误差
        # 列边界用模板真实竖线 x=122.36/132.30/146.71/161.97/177.52/192.36，
        # 每个数值都在所属格子中心。
        cxs = [122.36, 132.30, 146.71, 161.97, 177.52, 192.36]
        c_top, c_head, c_row = -555.13, -565.13, 6.0
        c_rows = max(len(checks), 1)
        _grid(cxs, c_top, c_head, c_rows)
        notes.append(_center_text(cxs[0], cxs[-1], c_top + 3.0,
                                  "孔深检查测量结果表", 4.0, 3.8, 2.0))
        # 2表.MPJ 孔深检查表：次序竖排隔1.2；标题隔0.4、误差/备注0.8。
        check_titles = ["次序", "测量孔深", "记录孔深", "误差", "备注"]
        check_tracks = [1.2, 0.4, 0.4, 0.8, 0.8]
        for j, title in enumerate(check_titles):
            ty = c_top - 0.9 if j == 0 else c_top - 4.5
            notes.append(_center_text(cxs[j], cxs[j + 1], ty,
                                      title, 3.0, 3.0, check_tracks[j],
                                      vertical=(j == 0)))
        check_units = ["", "(m)", "(m)", "(m)", ""]
        for j, unit in enumerate(check_units):
            if unit:
                notes.append(_center_text(cxs[j], cxs[j + 1], c_top - 8.6,
                                          unit, 3.0, 3.0, 0.4))
        for i, dc in enumerate(checks):
            cy = c_head - (i + 0.5) * c_row
            second = dc.get("after")
            if second is None or second == "":
                second = dc.get("before")
            vals = [str(i + 1), _fmt2(dc.get("depth")), _fmt2(second),
                    str(dc.get("diff", "")), str(dc.get("remark", ""))]
            for j, v in enumerate(vals):
                if v:
                    notes.append(_center_num(cxs[j], cxs[j + 1], cy, v))

        # ---- 静态线（图框、表头、图签）
        # 图签线宽照参考 图签.WL：外框(idx 98~101) 0.2、内部(idx 102~110) 0.1。
        for idx in LINE_STATIC:
            ln = self.lines_tpl.get(idx)
            if ln is not None:
                ln = copy.deepcopy(ln)
                if 98 <= idx <= 101:
                    ln.width = 0.2
                elif 98 <= idx <= 110:
                    ln.width = 0.1
                lines.append(adapt_line(ln))

        # ---- 横线：严格按 ZK502 模板的列范围与生成规则
        # 逐线核对模板 .WL 得到的真实规律（不要凭空画不存在的线）：
        #   回次分隔线 = (20,80)，每个回次结束深度一条
        #   分层线     = (80,230)，仅在分层换层深度（终孔那条与图框底重合，跳过）
        #   样品线     = (240,370)，样品起止深度
        #   结构线     = (3.5,16.5)，孔径变化深度
        seen = set()
        for r in runs:
            dep = float(r.get("end") or 0)
            if dep in seen:
                continue
            seen.add(dep)
            y = -dep * MM_PER_M
            lines.append(_line([(20.0, y), (80.0, y)], 0.2))
        for ly in layers:
            dep = float(ly.get("boundary") or 0)
            if dep <= 0:
                continue
            y = -dep * MM_PER_M
            if abs(y - body_bottom) < 0.1:   # 终孔线与图框底线重合
                continue
            # 描述写不下时：左段横线(80→146)在真实层界，斜线向下拉到
            # 描述块底，再接右段横线(错位处→230)。斜线方位正北160°/正东
            # 70°，即与水平成 70°，落差=水平投影×tan70°。
            d_edge = desc_edge.get(dep, dep * MM_PER_M)
            if d_edge > dep * MM_PER_M + 0.05:
                drop = d_edge - dep * MM_PER_M
                run = drop / math.tan(math.radians(70.0))
                xd = min(230.0, 146.0 + run)
                y2 = -d_edge
                lines.append(_line([(80.0, y), (146.0, y)], 0.2))
                lines.append(_line([(146.0, y), (xd, y2)], 0.2))
                lines.append(_line([(xd, y2), (230.0, y2)], 0.2))
            else:
                lines.append(_line([(80.0, y), (230.0, y)], 0.2))
        # 钻孔结构：每一段按孔径画两条竖线，孔径变化处用台阶横线连接。
        # 孔径直径(mm)→图上宽度：半宽 = 直径/20（130→6.5、110→5.5、91→4.55），
        # 与成品图一致（x=3.5/16.5、4.5/15.5、5.45/14.55）。不画任何花纹。
        prev_half = None
        for stt in structs:
            d0 = float(stt.get("start") or 0)
            d1 = float(stt.get("end") or d0)
            dia = _num(stt.get("diameter")) or 0
            if d1 <= d0 or dia <= 0:
                continue
            half = dia / 20.0
            xL, xR = 10.0 - half, 10.0 + half
            y0, y1 = -d0 * MM_PER_M, -d1 * MM_PER_M
            lines.append(_line([(xL, y0), (xL, y1)], 0.2))
            lines.append(_line([(xR, y0), (xR, y1)], 0.2))
            if prev_half is not None and abs(prev_half - half) > 1e-6:
                pL, pR = 10.0 - prev_half, 10.0 + prev_half
                lines.append(_line([(pL, y0), (xL, y0)], 0.2))
                lines.append(_line([(pR, y0), (xR, y0)], 0.2))
            lines.append(_line([(xL, y1), (xR, y1)], 0.2))
            prev_half = half
        sp_seen = set()
        for sp in samples:
            # 样品的"自"和"至"都要有横线；范围严格从样品编号列到单次值列。
            for key in ("start", "end"):
                dep = float(sp.get(key) or 0)
                if dep <= 0:
                    continue
                dep = round(dep, 4)
                if dep in sp_seen:
                    continue
                sp_seen.add(dep)
                lines.append(_line([(240.0, -dep * MM_PER_M),
                                    (370.0, -dep * MM_PER_M)], 0.2))

        # ---- 不绘制任何花纹：模板里的岩性/结构花纹属于 ZK502 自身数据，
        # 缩放过来既不准确，又会出现成品图上没有的杂乱线条。

        # ---- 动水位曲线
        if len(waters) >= 2:
            vals = [float(w.get("value") or 0) for w in waters]
            lo, hi = min(vals), max(vals)
            span = max(hi - lo, 1.0)
            pts = []
            for w in waters:
                x = 371.0 + (float(w.get("value") or 0) - lo) / span * 10.0
                pts.append((x, -float(w.get("depth") or 0) * MM_PER_M))
            lines.append(_line(pts, 0.15))

        # ---- 区（面）：岩性柱轮廓区 + 钻孔结构段轮廓区（都不加填充花纹）。
        prev = 0.0
        for ly in layers:
            b = float(ly.get("boundary") or prev)
            regions.append(_region([(123.0, -prev * MM_PER_M),
                                    (143.0, -prev * MM_PER_M),
                                    (143.0, -b * MM_PER_M),
                                    (123.0, -b * MM_PER_M),
                                    (123.0, -prev * MM_PER_M)], 0.2))
            prev = b
        # 钻孔结构也要造区：按孔径半宽生成对称矩形面，与结构竖线框一致。
        for stt in structs:
            d0 = float(stt.get("start") or 0)
            d1 = float(stt.get("end") or d0)
            dia = _num(stt.get("diameter")) or 0
            if d1 <= d0 or dia <= 0:
                continue
            half = dia / 20.0
            xL, xR = 10.0 - half, 10.0 + half
            y0, y1 = -d0 * MM_PER_M, -d1 * MM_PER_M
            regions.append(_region([(xL, y0), (xR, y0),
                                    (xR, y1), (xL, y1), (xL, y0)], 0.2))
        return notes, lines, regions


def _num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def extent_of(notes, lines, regions):
    pts = []
    for n in notes:
        if getattr(n, "is_layout", False):
            pts += [(n.x, n.y), (n.x + max(n.layout_w, 1), n.y)]
        else:
            pts += [(n.x, n.y), (n.x + max(n.ext or n.w, 1), n.y + max(n.h, 1))]
    for ln in lines:
        pts += ln.pts
    for rg in regions:
        pts += rg.pts
    if not pts:
        return (0.0, 0.0, 410.0, PAGE_H + 100.0)
    xs = [p[0] for p in pts]
    ys = [p[1] for p in pts]
    return (min(xs) - 2, min(ys) - 2, max(xs) + 2, max(ys) + 2)


def export(data: dict, out_dir: str, template_dir=None, base_name=None) -> dict:
    """生成 .wt/.wl/.wp/.mpj 到目录，返回路径字典。"""
    builder = ChartBuilder(template_dir)
    notes, lines, regions = builder.build(data)
    # build_binary 会跳过空文本注记（如表格未填的日期/孔号），这里提前过滤，
    # 保证统计数与读回校验一致——否则"简化表格/缺字段表格"导出会误报校验失败。
    notes = [n for n in notes
             if str(getattr(n, "text", "") or "").replace("\x00", "").strip()]
    os.makedirs(out_dir, exist_ok=True)
    base = base_name or data["header"].get("hole") or "ZK"
    base = "".join(ch for ch in str(base) if ch not in '\\/:*?"<>|') or "ZK"
    paths = {k: os.path.join(out_dir, "%s.%s" % (base, k))
             for k in ("wt", "wl", "wp", "mpj")}
    ext_all = extent_of(notes, lines, regions)
    ext_n = MG.notes_extent(notes, ext_all)
    ext_l = MG.lines_extent(lines, ext_all)
    ext_p = MG.regions_extent(regions, ext_all) if regions else ext_all
    with open(paths["wt"], "wb") as f:
        f.write(MG.build_binary("wt", notes, lines, regions, ext_n))
    with open(paths["wl"], "wb") as f:
        f.write(MG.build_binary("wl", notes, lines, regions, ext_l))
    with open(paths["wp"], "wb") as f:
        f.write(MG.build_binary("wp", notes, lines, regions, ext_p))
    layers = [(2, paths["wp"], ext_p), (0, paths["wl"], ext_l),
              (1, paths["wt"], ext_n)]
    with open(paths["mpj"], "wb") as f:
        f.write(MG.build_mpj(layers, ext_all))

    # 读回校验（中文整串、图元数、工程登记）
    got_n, _ = MG.read_back("wt", paths["wt"])
    got_l, _ = MG.read_back("wl", paths["wl"])
    got_p, _ = MG.read_back("wp", paths["wp"])
    if len(got_n) != len(notes) or len(got_l) != len(lines) or len(got_p) != len(regions):
        raise RuntimeError("生成结果读回校验失败：点 %d/%d 线 %d/%d 区 %d/%d" % (
            len(got_n), len(notes), len(got_l), len(lines), len(got_p), len(regions)))
    paths["dir"] = out_dir
    paths["stats"] = {"notes": len(notes), "lines": len(lines), "regions": len(regions)}
    return paths
