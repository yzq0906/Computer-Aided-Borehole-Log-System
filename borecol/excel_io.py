# -*- coding: utf-8 -*-
"""钻孔柱状图数据模板读写。

以 ZK301.xls 为原始版式，按「字段位置」解析，不做整表二维化。
读：支持 .xls(xlrd) / .xlsx(openpyxl)
写：统一输出 .xlsx，保留原表所有单元格值，仅覆盖可编辑字段，
    并在右侧补上柱状图需要但原表没有的字段（AA~AD）。
"""
from __future__ import annotations

import os
import re
from copy import deepcopy

from . import headers as HD

SHEET = "输入"

# 内置标准数据表标识：只有从本系统【提取标准数据表】导出的模板才带这张
# 隐藏工作表。其他任何表格（含旧版模板、第三方表）一律拒绝读取。
MARK_SHEET = "系统模板标识"
MARK_TOKEN = "BOREHOLE-LOG-STD-TEMPLATE-V22"
MARK_FIELD = "模板版本"
MARK_VALUE = "v2.2"


def is_official_template(path: str) -> bool:
    """判断是否为软件内置标准数据表（含隐藏标识工作表且令牌正确）。"""
    try:
        ext = os.path.splitext(path)[1].lower()
        if ext not in (".xlsx", ".xlsm"):
            return False
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            if MARK_SHEET not in wb.sheetnames:
                return False
            ws = wb[MARK_SHEET]
            token = ""
            for row in ws.iter_rows(min_row=1, max_row=6, max_col=2,
                                    values_only=True):
                for v in row:
                    if v is not None and str(v).strip() == MARK_TOKEN:
                        token = MARK_TOKEN
                        break
                if token:
                    break
            return token == MARK_TOKEN
        finally:
            wb.close()
    except Exception:
        return False


def _cell(v):
    """单元格 → 文本（保留日期原样，数值去掉尾随 .0）。"""
    if v is None:
        return ""
    if isinstance(v, float):
        if abs(v - round(v)) < 1e-9:
            return str(int(round(v)))
        return ("%.6f" % v).rstrip("0").rstrip(".")
    return str(v).strip()


def _num(v, default=None):
    if v is None or v == "":
        return default
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace("米", "").replace("°", "")
    m = re.search(r"[-+]?\d+(?:\.\d+)?", s)
    return float(m.group()) if m else default


def _rows_from_xls(path):
    import xlrd
    book = xlrd.open_workbook(path, formatting_info=False)
    sh = book.sheet_by_name(SHEET) if SHEET in book.sheet_names() else book.sheet_by_index(0)
    rows = []
    for r in range(sh.nrows):
        rows.append([sh.cell_value(r, c) for c in range(sh.ncols)])
    return rows


def _rows_from_xlsx(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb[SHEET] if SHEET in wb.sheetnames else wb.worksheets[0]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()
    return rows


def read_rows(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xls":
        return _rows_from_xls(path)
    if ext in (".xlsx", ".xlsm"):
        return _rows_from_xlsx(path)
    raise ValueError("仅支持 .xls / .xlsx 表格文件")


def _at(rows, r, c):
    r -= 1
    c -= 1
    if r < 0 or c < 0 or r >= len(rows):
        return ""
    row = rows[r]
    return row[c] if c < len(row) else ""


def _parse_legacy(path: str) -> dict:
    rows = read_rows(path)
    d = {
        "source": os.path.abspath(path),
        "sheet": SHEET,
        "header": {
            "mine": _cell(_at(rows, 1, 6)),              # F1 矿段名
            "hole": _cell(_at(rows, 1, 11)),             # K1 钻孔编号
            "open_date": _cell(_at(rows, 1, 2)),         # B1
            "end_date": _cell(_at(rows, 2, 2)),          # B2
            "scale_den": _num(_at(rows, 2, 7), 100),     # G2 比例尺分母
            "scale_num": _cell(_at(rows, 2, 6)) or "1:",  # F2
            "azimuth": _cell(_at(rows, 2, 10)),          # J2
            "dip": _cell(_at(rows, 2, 12)),              # L2
            "x": _num(_at(rows, 2, 14)),                 # N2
            "y": _num(_at(rows, 2, 16)),                 # P2
            "z": _num(_at(rows, 2, 18)),                 # R2
            "fig_from": _num(_at(rows, 4, 2)),           # B4
            "fig_to": _num(_at(rows, 4, 3)),             # C4
            "fig_no": _cell(_at(rows, 4, 4)),            # D4
            "order_no": _cell(_at(rows, 4, 5)),          # E4
        },
        "sign": {},
        "runs": [], "layers": [], "samples": [], "structure": [],
        "survey": [], "depth_check": [], "water": [], "flags": [],
        "_rows": rows,
    }
    h = d["header"]
    h["scale"] = "1:%d" % int(h["scale_den"] or 100)

    # 图签：A14:D20
    for r in range(14, 21):
        a, b, c, dd = (_cell(_at(rows, r, k)) for k in (1, 2, 3, 4))
        if a and a != "总图签":
            d["sign"][a] = b
        if c:
            d["sign"][c] = dd

    # 主表：第 4 行起
    max_row = min(max(62, len(rows)), 80)
    struct_start = struct_end = None
    survey_start = survey_end = None
    check_start = None
    for r in range(3, max_row + 1):
        a = _cell(_at(rows, r, 1))
        b = _cell(_at(rows, r, 2))
        c = _cell(_at(rows, r, 3))
        if a == "自" and "孔径" in c:
            struct_start = r + 1
        if struct_start and r >= struct_start and "钻孔弯曲" in a:
            struct_end = r
        if "钻孔弯曲" in a:
            survey_start = r + 2
        if survey_start and r >= survey_start and "孔深" in a and "检查" in a:
            survey_end = r
        if "孔深" in a and "检查" in a:
            check_start = r + 2

    sample_idx = 0
    for r in range(4, max_row + 1):
        def g(c):
            return _at(rows, r, c)

        no = _num(g(6))
        if no is not None:
            d["runs"].append({
                "row": r, "no": int(no),
                "start": _num(g(7), 0.0), "end": _num(g(8), 0.0),
                "advance": _num(g(9), 0.0), "core": _num(g(10), 0.0),
                "recovery": _num(g(11), 0.0),
            })

        boundary = _num(g(14))
        desc = _cell(g(16))
        if (boundary is not None and boundary > 0) or desc:
            d["layers"].append({
                "row": r, "no": _num(g(15), len(d["layers"]) + 1),
                "recovery": _num(g(12)), "thickness": _num(g(13)),
                "boundary": boundary, "desc": desc, "pattern": _cell(g(17)),
            })

        sample_no = _cell(g(18))
        if sample_no and "总图签" not in sample_no:
            # Y/Z 列按样品顺序对应补充字段
            ay = _cell(g(25)) if sample_idx == 0 else _cell(g(25))
            water_depth = _num(g(27))
            water_val = _num(g(28))
            angle = _num(g(29))
            remark = _cell(g(30))
            d["samples"].append({
                "row": r, "no": sample_no,
                "analysis_no": _cell(g(19)) or ay,
                "start": _num(g(20)), "end": _num(g(21)),
                "length": _num(g(22)), "core": _num(g(23)),
                "recovery": _num(g(24)), "single_value": _cell(g(26)),
            })
            if water_depth is not None:
                d["water"].append({"depth": water_depth, "value": water_val or 0.0})
            if angle is not None or remark:
                d["flags"].append({"depth": _num(g(21)) or 0.0,
                                   "angle": angle, "remark": remark})
            sample_idx += 1

        # 钻孔结构：A/B 为深度、C 为孔径
        a_num = _num(g(1))
        diam = _num(g(3))
        if (struct_start and struct_end and struct_start <= r < struct_end
                and a_num is not None and diam is not None):
            d["structure"].append({
                "start": a_num, "end": _num(g(2), a_num),
                "diameter": diam, "material": _num(g(4), 0),
                "length": _num(g(5)),
            })

        if (survey_start and survey_end and survey_start <= r < survey_end
                and a_num is not None):
            d["survey"].append({"depth": a_num,
                                "azimuth": _cell(g(2)), "dip": _cell(g(3))})
        if check_start and r >= check_start and a_num is not None:
            d["depth_check"].append({"depth": a_num,
                                     "before": _num(g(2)), "after": _num(g(3)),
                                     "diff": _cell(g(4))})

    # 默认补充数据（保证图面完整，可在软件里改）
    if not d["survey"]:
        d["survey"] = [
            {"depth": 50.0, "azimuth": "90°", "dip": "0°"},
            {"depth": 84.1, "azimuth": "89.9°", "dip": "0°"},
        ]
    if not d["depth_check"]:
        d["depth_check"] = [
            {"depth": 50.0, "before": 49.53, "after": 49.54, "diff": "+0.01"},
            {"depth": 84.1, "before": 49.79, "after": 49.84, "diff": "+0.05"},
        ]
    if not d["water"]:
        d["water"] = []
    return d


def parse(path: str) -> dict:
    """通用解析：按【表头文字/标签文字】识别，不再绑定 ZK301 的固定单元格。

    只接受软件内置标准数据表（含隐藏标识工作表）；其他模板一律拒绝。
    解析出的列/行位置写进 _layout，保存表格时按原位置回写。
    """
    if not is_official_template(path):
        raise ValueError(
            "仅支持读取本系统内置的标准数据表。\n"
            "请执行【文件 → 提取标准数据表】取得模板，在模板内修改数据后再导入。\n"
            "其他来源的表格（含旧版模板）不支持读取。")
    rows = read_rows(path)
    nrows = len(rows)
    ncols = max((len(r) for r in rows), default=0)
    d = {
        "source": os.path.abspath(path), "sheet": SHEET,
        "header": {
            "mine": "", "hole": "", "open_date": "", "end_date": "",
            "scale_den": 100.0, "scale_num": "1:", "azimuth": "", "dip": "",
            "x": None, "y": None, "z": None,
            "fig_from": None, "fig_to": None, "fig_no": "", "order_no": "",
        },
        "sign": {},
        "runs": [], "layers": [], "samples": [], "structure": [],
        "survey": [], "depth_check": [], "water": [], "flags": [],
        "_rows": rows, "_layout": {},
    }
    h = d["header"]
    at = lambda r, c: _at(rows, r, c)
    txt = lambda r, c: _cell(at(r, c))

    # 表头别名：用户自定义列名 + 默认关键词。大写字段用 upper 匹配。
    _alias_cache = {}
    def A(key):
        if key not in _alias_cache:
            _alias_cache[key] = HD.aliases(key)
        return _alias_cache[key]

    def has(s, key):
        """s 是否命中字段 key 的任一别名（大小写不敏感）。

        短别名（<=2 字，如“自/至/RQD”）用精确匹配，避免“自然”误命中“自”；
        长别名用包含匹配，容忍“自(m)”这类带单位写法。用户自定义别名按原样
        纳入：短名精确、长名包含。
        """
        cell = str(s).strip()
        sup = cell.upper()
        for k in A(key):
            if not k:
                continue
            ku = k.strip().upper()
            if len(ku) <= 2:
                if sup == ku:
                    return True
            elif ku in sup:
                return True
        return False

    def find_text(keys, r0=1, r1=None, c0=1, c1=None, exact=False, limit=None):
        r1 = min(r1 or nrows, nrows)
        c1 = min(c1 or ncols, ncols)
        for r in range(max(1, r0), r1 + 1):
            for c in range(max(1, c0), c1 + 1):
                s = txt(r, c)
                if not s:
                    continue
                for k in keys:
                    if (s == k) if exact else (k in s):
                        if limit is not None and limit(s):
                            continue
                        return r, c
        return None

    def right_value(r, c, span=6):
        for cc in range(c + 1, min(ncols, c + span) + 1):
            v = at(r, cc)
            if v not in (None, ""):
                return v
        return ""

    def nearby_value(r, c):
        for rr, cc in ((r, c + 1), (r + 1, c), (r + 1, c + 1),
                       (r + 1, c - 1), (r, c - 1), (r + 2, c),
                       (r + 2, c + 1), (r + 2, c - 1)):
            if 1 <= rr <= nrows and 1 <= cc <= ncols:
                v = at(rr, cc)
                if v not in (None, ""):
                    return v
        return ""

    def numeric_nearby(r, c):
        for rr, cc in ((r + 1, c), (r + 1, c - 1), (r + 1, c + 1),
                       (r + 1, c - 2), (r + 1, c + 2), (r + 2, c),
                       (r + 2, c - 1), (r + 2, c + 1),
                       (r, c - 1), (r, c + 1)):
            if 1 <= rr <= nrows and 1 <= cc <= ncols:
                n = _num(at(rr, cc))
                if n is not None:
                    return n
        return None

    info = {}
    # ---------- 基本信息：按标签找值（支持表头别名） ----------
    for key in ("mine", "hole", "open_date", "end_date", "azimuth", "dip"):
        pos = find_text(A(key), 1, min(4, nrows))
        if pos:
            info[key] = pos
            h[key] = _cell(right_value(*pos))

    scale_den = 100.0
    pos = find_text(A("scale"), 1, min(3, nrows))
    if pos:
        info["scale"] = pos
        v = _cell(right_value(*pos))
        m = re.search(r"(\d+)\s*[:：]\s*(\d+)", v)
        if m:
            scale_den = float(m.group(2))
        else:
            n = _num(_cell(at(pos[0], pos[1] + 2)) or
                     _cell(at(pos[0] + 1, pos[1] + 1)))
            if n:
                scale_den = n
    h["scale_den"] = scale_den
    h["scale_num"] = "1:"
    h["scale"] = "1:%d" % int(scale_den)

    for key, label in (("x", "X"), ("y", "Y"), ("z", "H")):
        pos = find_text([label], 1, min(4, nrows), exact=True)
        if pos:
            info[key] = pos
            h[key] = numeric_nearby(*pos)

    # 图序号区
    pos = find_text(A("fig"), 1, min(10, nrows))
    if pos:
        hr = pos[0]
        fig_cols = {}
        for c in range(pos[1], min(ncols, pos[1] + 4) + 1):
            s = txt(hr, c)
            if has(s, "start"):
                fig_cols["fig_from"] = c
            elif has(s, "end"):
                fig_cols["fig_to"] = c
            elif has(s, "fig_no"):
                fig_cols["fig_no"] = c
            elif has(s, "order_no"):
                fig_cols["order_no"] = c
        dr = hr + 1
        for key, c in fig_cols.items():
            v = at(dr, c)
            h[key] = _num(v) if key in ("fig_from", "fig_to") else _cell(v)
        info["fig"] = (hr, fig_cols)

    # ---------- 主表表头：按文字识别列（搜索范围放宽：主表可能被
    # 推到辅助表之后） ----------
    hdr = None
    for r in range(1, min(140, nrows) + 1):
        texts = [txt(r, c) for c in range(1, ncols + 1)]
        # 主表表头：必须有“回次”，且回次/自/至/进尺/岩芯长等命中两项以上。
        # （辅助表“钻孔结构”表头也有自/至，靠“回次”排除误判。）
        if not any(has(s, "run_no") for s in texts):
            continue
        probe = ("run_no", "start", "end", "advance", "core", "recovery",
                 "sample_no")
        hits = sum(any(has(s, k) for k in probe) for s in texts)
        if hits >= 2:
            hdr = r
            break
    if hdr is None:
        hdr = 1
    sample_col = None
    for c in range(1, ncols + 1):
        s = txt(hdr, c)
        if has(s, "sample_no"):
            sample_col = c
            break
    cols = {}
    main_start = None
    for c in range(1, ncols + 1):
        s = txt(hdr, c)
        if has(s, "run_no"):
            main_start = c
            break
    if main_start is None:
        main_start = 6
    for c in range(main_start, ncols + 1):
        s = txt(hdr, c)
        if not s:
            continue
        key = None
        if sample_col is None or c < sample_col:
            if has(s, "run_no"):
                key = "run_no"
            elif has(s, "start") and "start" not in cols:
                key = "start"
            elif has(s, "end") and "end" not in cols:
                key = "end"
            elif has(s, "advance"):
                key = "advance"
            elif has(s, "core") and "core" not in cols:
                key = "core"
            elif has(s, "recovery") and "recovery" not in cols:
                key = "recovery"
            elif has(s, "layer_recovery"):
                key = "layer_recovery"
            elif has(s, "thickness"):
                key = "thickness"
            elif has(s, "boundary"):
                key = "boundary"
            elif has(s, "layer_no"):
                key = "layer_no"
            elif has(s, "desc"):
                key = "desc"
            elif has(s, "pattern"):
                key = "pattern"
        else:
            if has(s, "sample_no"):
                key = "sample_no"
            elif has(s, "analysis_no") and "analysis_no" not in cols:
                key = "analysis_no"
            elif has(s, "sample_start") and "sample_start" not in cols:
                key = "sample_start"
            elif has(s, "sample_end") and "sample_end" not in cols:
                key = "sample_end"
            elif has(s, "length"):
                key = "length"
            elif has(s, "sample_core") and "sample_core" not in cols:
                key = "sample_core"
            elif has(s, "sample_recovery"):
                key = "sample_recovery"
            elif has(s, "single_value"):
                key = "single_value"
        if key and key not in cols:
            cols[key] = c

    # 补充列（分析编号/单次值/动水位/夹角/备注）可能在上一行表头
    for r in (hdr - 1, hdr):
        if r < 1:
            continue
        for c in range(1, ncols + 1):
            s = txt(r, c)
            if not s:
                continue
            if has(s, "water_depth"):
                cols.setdefault("water_depth", c)
            elif has(s, "water_value"):
                cols.setdefault("water_value", c)
            elif has(s, "angle"):
                cols.setdefault("angle", c)
            elif has(s, "remark"):
                cols.setdefault("remark", c)
            elif has(s, "single_value"):
                cols.setdefault("single_value", c)
            elif has(s, "analysis_no") and c > (sample_col or 0):
                cols["analysis_no"] = c

    def C(name, default=None):
        return at(r, cols.get(name, default)) if (cols.get(name, default)) else ""

    max_row = min(max(80, nrows), 600)
    for r in range(hdr + 1, max_row + 1):
        no = _num(C("run_no", 6))
        if no is not None:
            d["runs"].append({
                "row": r, "no": int(no),
                "start": _num(C("start", 7), 0.0), "end": _num(C("end", 8), 0.0),
                "advance": _num(C("advance", 9), 0.0),
                "core": _num(C("core", 10), 0.0),
                "recovery": _num(C("recovery", 11), 0.0),
            })
        boundary = _num(C("boundary", 14))
        desc = _cell(C("desc", 16))
        if (boundary is not None and boundary > 0) or desc:
            d["layers"].append({
                "row": r, "no": _num(C("layer_no", 15), len(d["layers"]) + 1),
                "recovery": _num(C("layer_recovery", 12)),
                "thickness": _num(C("thickness", 13)),
                "boundary": boundary, "desc": desc,
                "pattern": _cell(C("pattern", 17)),
            })
        sample_no = _cell(C("sample_no", 18))
        # 动水位/夹角/备注独立于样品读取（原表版式里它们按行混填）
        water_depth = _num(C("water_depth", 25))
        water_val = _num(C("water_value", 26))
        angle = _num(C("angle", 27))
        remark = _cell(C("remark", 28))
        if water_depth is not None:
            d["water"].append({"depth": water_depth, "value": water_val or 0.0})
        if angle is not None or remark:
            d["flags"].append({"depth": _num(C("sample_end", 20)) or 0.0,
                               "angle": angle, "remark": remark})
        if sample_no and "总图签" not in sample_no:
            d["samples"].append({
                "row": r, "no": sample_no,
                "analysis_no": _cell(C("analysis_no", 18)) or _cell(C("analysis_no", 23)),
                "start": _num(C("sample_start", 19)),
                "end": _num(C("sample_end", 20)),
                "length": _num(C("length", 21)),
                "core": _num(C("sample_core", 22)),
                # 标准模板的样品区无“采取率”列（原默认 24 是空白间隔列），
                # 删列后 24 变成“单次值”，故改为 0=不读取，避免串列。
                "recovery": _num(C("sample_recovery", 0)),
                "single_value": _cell(C("single_value", 24)),
            })

    # ---------- 图签：按标签文字识别 ----------
    sign_labels = {"拟编", "审核", "制图", "微机制图", "总工程师", "法定代表人",
                   "单位", "顺序号", "图号", "比例尺", "日期", "资料来源"}
    sign_pos = {}
    for r in range(1, min(120, nrows) + 1):
        for c in range(1, min(8, ncols) + 1):
            s = txt(r, c)
            if s in sign_labels:
                sign_pos[s] = (r, c)
                v = _cell(right_value(r, c, 3))
                if v:
                    d["sign"][s] = v
    d["sign"].setdefault("单位", h.get("mine", ""))

    # ---------- 辅助表：按标题/表头文字识别，行数不限 ----------
    def aux_table(title_keys, header_keys, max_rows=30):
        t = find_text(title_keys, 1, min(130, nrows), 1, min(10, ncols))
        if not t:
            return None, {}, []
        tr, tc = t
        hr = None
        for rr in range(tr + 1, min(tr + 4, nrows) + 1):
            if any(k in txt(rr, cc) for k in header_keys
                   for cc in range(tc, min(ncols, tc + 8) + 1)):
                hr = rr
                break
        if hr is None:
            hr = tr + 1
        hcols = {}
        for cc in range(tc, min(ncols, tc + 10) + 1):
            s = txt(hr, cc)
            if not s:
                if hcols:
                    break
                continue
            hcols[cc] = s
        return (tr, hr, list(hcols.keys())), hcols, list(hcols.keys())

    layout_aux = {}
    # 钻孔结构
    info_aux, hcols, hcol_list = aux_table(
        A("structure"), A("diameter") + A("material") + A("seal_length"))
    if info_aux:
        layout_aux["structure"] = info_aux
        c_self, c_end, c_diam, c_mat, c_len = (
            hcol_list[0] if len(hcol_list) > 0 else 1,
            hcol_list[1] if len(hcol_list) > 1 else 2,
            hcol_list[2] if len(hcol_list) > 2 else 3,
            hcol_list[3] if len(hcol_list) > 3 else 4,
            hcol_list[4] if len(hcol_list) > 4 else 5)
        for r in range(info_aux[1] + 1, min(info_aux[1] + max_row, nrows) + 1):
            a = _num(at(r, c_self))
            diam = _num(at(r, c_diam))
            if a is None and diam is None:
                break
            d["structure"].append({
                "start": a, "end": _num(at(r, c_end), a),
                "diameter": diam, "material": _num(at(r, c_mat), 0),
                "length": _num(at(r, c_len)),
            })
    # 钻孔弯曲度
    info_aux, hcols, hcol_list = aux_table(
        A("survey"), A("survey_depth") + A("azimuth") + A("dip"))
    if info_aux:
        layout_aux["survey"] = info_aux
        sc = {}
        for cc, s in hcols.items():
            if has(s, "survey_order"):
                sc["order"] = cc
            elif has(s, "survey_depth"):
                sc["depth"] = cc
            elif has(s, "azimuth"):
                sc["azimuth"] = cc
            elif has(s, "dip"):
                sc["dip"] = cc
            elif has(s, "remark"):
                sc["remark"] = cc
        depth_c = sc.get("depth", hcol_list[0])
        az_c = sc.get("azimuth", hcol_list[1] if len(hcol_list) > 1 else depth_c + 1)
        dip_c = sc.get("dip", hcol_list[2] if len(hcol_list) > 2 else depth_c + 2)
        rm_c = sc.get("remark")
        for r in range(info_aux[1] + 1, min(info_aux[1] + max_row, nrows) + 1):
            a = _num(at(r, depth_c))
            if a is None:
                # 参考 2表 排版有独立单位行（(m)/(度)），它不是数据行。
                raw = str(txt(r, depth_c))
                if any(k in raw for k in ("(", "（", "m", "米", "度")):
                    continue
                break
            d["survey"].append({
                "depth": a,
                "azimuth": _cell(at(r, az_c)),
                "dip": _cell(at(r, dip_c)),
                "remark": _cell(at(r, rm_c)) if rm_c else "",
            })
    # 孔深检查：统一 5 列「次序 / 深度 / 丈量孔深 / 记录孔深 / 误差」，
    # 兼容旧版没有“次序”列的 4 列表格——按【表头文字】定位各列。
    info_aux, hcols, hcol_list = aux_table(
        A("depth_check"), ["丈量", "测量", "记录", "误差", "差值", "备注"])
    if info_aux:
        layout_aux["depth_check"] = info_aux
        dc = {}
        for cc, s in hcols.items():
            if has(s, "survey_order"):
                dc["order"] = cc
            elif "误差" in s or "差值" in s:
                dc["diff"] = cc
            elif "丈量" in s and "后" in s:
                dc["after"] = cc
            elif "丈量" in s:
                dc["before"] = cc
            elif "记录" in s:
                dc["after"] = cc
            elif "深度" in s or "孔深" in s or "测量" in s:
                dc["depth"] = cc
            elif "备注" in s:
                dc["remark"] = cc
        base = hcol_list[0] if hcol_list else info_aux[2][0]
        depth_c = dc.get("depth", base)
        before_c = dc.get("before", depth_c + 1)
        after_c = dc.get("after", before_c + 1)
        diff_c = dc.get("diff", after_c + 1)
        for r in range(info_aux[1] + 1, min(info_aux[1] + max_row, nrows) + 1):
            a = _num(at(r, depth_c))
            if a is None:
                raw = str(txt(r, depth_c))
                if any(k in raw for k in ("(", "（", "m", "米", "度")):
                    continue
                break
            d["depth_check"].append({
                "depth": a, "before": _num(at(r, before_c)),
                "after": _num(at(r, after_c)), "diff": _cell(at(r, diff_c)),
                "remark": (_cell(at(r, dc["remark"]))
                           if dc.get("remark") is not None else ""),
            })

    d["_layout"] = {
        "header_row": hdr, "cols": cols, "sample_col": sample_col,
        "info": info, "aux": layout_aux, "sign": sign_pos,
    }
    return d


def check_data(d: dict) -> list:
    """读取完成后自动检查数据，返回 (级别, 项目, 说明) 列表。

    级别：'错误' 会影响成图，'提示' 仅提醒核对。只做逻辑一致性检查，
    不修改数据——用户仍可在数据维护面板里改正。
    """
    issues = []

    def add(level, item, msg):
        issues.append((level, item, msg))

    h = d.get("header", {})
    runs = d.get("runs", [])
    layers = d.get("layers", [])
    samples = d.get("samples", [])
    structs = d.get("structure", [])

    # 基本信息
    if not str(h.get("hole") or "").strip():
        add("错误", "钻孔编号", "未填写钻孔编号，成果文件将以默认名输出")
    scale = _num(h.get("scale_den"))
    if scale is None or scale <= 0:
        add("错误", "成图比例尺", "比例尺分母无效，不能小于或等于 0")
    for key, label in (("x", "孔口 X 坐标"), ("y", "孔口 Y 坐标"),
                       ("z", "孔口 H 高程")):
        if _num(h.get(key)) is None:
            add("提示", label, "未填写，图签对应位置将留空")

    # 回次
    if not runs:
        add("错误", "回次进尺", "没有读到任何回次记录，无法成图")
    prev = 0.0
    for i, r in enumerate(runs):
        s = _num(r.get("start"))
        e = _num(r.get("end"))
        if s is None or e is None or e < s:
            add("错误", "回次进尺", "第 %d 回次自/至深度无效（至小于自或为空）" % (i + 1))
            continue
        if abs(s - prev) > 0.005:
            add("错误", "回次进尺",
                "第 %d 回次起点 %.2f 与上回次终点 %.2f 不衔接" % (i + 1, s, prev))
        rc = _num(r.get("recovery"))
        if rc is not None and not (0 <= rc <= 100):
            add("错误", "回次进尺", "第 %d 回次采取率超出 0~100%%" % (i + 1))
        prev = e
    end_depth = max([_num(r.get("end")) or 0 for r in runs] or [0])
    if end_depth <= 0:
        add("错误", "回次进尺", "终孔深度无效，请检查最后一回次的“至”")

    # 分层
    if not layers:
        add("错误", "分层与岩性", "没有读到任何分层记录")
    prev_b = 0.0
    for i, ly in enumerate(layers):
        b = _num(ly.get("boundary"))
        if b is None or b <= prev_b:
            add("错误", "分层与岩性", "第 %d 层换层深度无效或未递增" % (i + 1))
            continue
        if not str(ly.get("desc") or "").strip():
            add("提示", "分层与岩性", "第 %d 层岩性描述为空" % (i + 1))
        rc = _num(ly.get("recovery"))
        if rc is not None and not (0 <= rc <= 100):
            add("错误", "分层与岩性", "第 %d 层分层采取率超出 0~100%%" % (i + 1))
        prev_b = b
    if layers and prev_b > 0 and end_depth > 0 and abs(prev_b - end_depth) > 0.05:
        add("提示", "分层与岩性",
            "最后分层深度 %.2f 与终孔深度 %.2f 不一致" % (prev_b, end_depth))

    # 样品
    for i, sp in enumerate(samples):
        s, e = _num(sp.get("start")), _num(sp.get("end"))
        if s is None or e is None or e < s:
            add("错误", "采样情况", "第 %d 件样品自/至深度无效" % (i + 1))
        elif end_depth > 0 and e > end_depth + 0.05:
            add("提示", "采样情况", "第 %d 件样品超出终孔深度" % (i + 1))

    # 钻孔结构
    prev_e = 0.0
    for i, st in enumerate(structs):
        s, e = _num(st.get("start")), _num(st.get("end"))
        dia = _num(st.get("diameter"))
        if s is None or e is None or e <= s:
            add("错误", "钻孔结构", "第 %d 段自/至深度无效" % (i + 1))
            continue
        if dia is None or dia <= 0:
            add("错误", "钻孔结构", "第 %d 段孔径无效" % (i + 1))
        if abs(s - prev_e) > 0.005:
            add("提示", "钻孔结构",
                "第 %d 段起点 %.2f 与上段终点 %.2f 不衔接" % (i + 1, s, prev_e))
        prev_e = e

    # 测量表
    for sv in d.get("survey", []):
        dep = _num(sv.get("depth"))
        if dep is not None and dep > end_depth > 0:
            add("提示", "钻孔弯曲测量", "测深 %.2f 超出终孔深度" % dep)
    for dc in d.get("depth_check", []):
        dep = _num(dc.get("depth"))
        before, after = _num(dc.get("before")), _num(dc.get("after"))
        if before is not None and after is not None and abs(after - before) > 0.1:
            add("提示", "孔深检查测量",
                "测深 %s 丈量与记录孔深相差 %.2f m" % (dep, after - before))

    return issues


def _col_letter(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _write_workbook_legacy(data: dict, path: str) -> str:
    """把模型写回表格：保留原表，只覆盖可编辑字段，并补齐右侧新增字段。"""
    import openpyxl
    rows = deepcopy(data.get("_rows", []))
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = data.get("sheet", SHEET)

    # 原表全部值写入（含原表头、图签、辅助表）
    for ri, row in enumerate(rows, start=1):
        for ci, v in enumerate(row, start=1):
            if v is not None and v != "":
                ws.cell(row=ri, column=ci, value=v)

    def put(r, c, v):
        ws.cell(row=r, column=c, value=v)

    h = data["header"]
    put(1, 6, h.get("mine", "")); put(1, 11, h.get("hole", ""))
    put(1, 2, h.get("open_date", "")); put(2, 2, h.get("end_date", ""))
    put(2, 6, "1:"); put(2, 7, _num(h.get("scale_den"), 100))
    put(2, 10, h.get("azimuth", "")); put(2, 12, h.get("dip", ""))
    put(2, 14, h.get("x")); put(2, 16, h.get("y")); put(2, 18, h.get("z"))
    put(4, 2, h.get("fig_from")); put(4, 3, h.get("fig_to"))
    put(4, 4, h.get("fig_no")); put(4, 5, h.get("order_no"))

    # 图签
    sign = data.get("sign", {})
    for r in range(14, 21):
        for c in (1, 3):
            label = _cell(_at(rows, r, c))
            if label in sign:
                put(r, c + 1, sign[label])

    # 回次/分层：写回原行；行号变化的部分追加到表尾
    max_row = max(62, len(rows))
    for i, run in enumerate(data.get("runs", [])):
        r = run.get("row") or (4 + i)
        if r > 2000:
            r = 4 + i
        for c, k in ((6, "no"), (7, "start"), (8, "end"), (9, "advance"),
                     (10, "core"), (11, "recovery")):
            put(r, c, run.get(k))
    for i, ly in enumerate(data.get("layers", [])):
        r = ly.get("row") or (4 + i)
        for c, k in ((12, "recovery"), (13, "thickness"), (14, "boundary"),
                     (15, "no"), (16, "desc"), (17, "pattern")):
            put(r, c, ly.get(k))

    # 样品 + 柱状图补充字段（Y/Z/AA/AB/AC/AD）
    for c, title in ((25, "分析编号"), (26, "单次值"),
                     (27, "动水位深度(m)"), (28, "动水位读数(m)"),
                     (29, "标志面与岩心轴夹角(°)"), (30, "备注")):
        put(2, c, title)
    for c, title in ((7, "自"), (8, "至"), (9, "进尺"), (10, "岩心长"),
                     (11, "回次采取率"), (12, "分层采取率"), (13, "分层厚度"),
                     (14, "换层深度"), (15, "层位"), (16, "岩性描述"),
                     (17, "填充色/图案号")):
        pass  # 原表表头已存在，不改
    for i, sp in enumerate(data.get("samples", [])):
        r = sp.get("row") or (4 + i)
        for c, k in ((18, "no"), (19, "analysis_no"), (20, "start"), (21, "end"),
                     (22, "length"), (23, "core"), (24, "recovery"), (26, "single_value")):
            put(r, c, sp.get(k))

    # 新增字段的数值行：按样品行对齐，水位/夹角/备注允许少于样品数
    for i in range(len(data.get("samples", [])) or len(data.get("runs", []))):
        r = 4 + i
        if i < len(data.get("samples", [])):
            r = data["samples"][i].get("row", r)
        if i < len(data.get("water", [])):
            w = data["water"][i]
            put(r, 27, w.get("depth")); put(r, 28, w.get("value"))
        if i < len(data.get("flags", [])):
            f = data["flags"][i]
            put(r, 29, f.get("angle")); put(r, 30, f.get("remark"))

    # 钻孔结构 / 测斜 / 孔深检查：从原位置起按行写
    struct_rows = [r for r in range(3, 62) if _num(_at(rows, r, 3)) is not None]
    for i, st in enumerate(data.get("structure", [])):
        r = struct_rows[i] if i < len(struct_rows) else 24 + i
        for c, k in ((1, "start"), (2, "end"), (3, "diameter"),
                     (4, "material"), (5, "length")):
            put(r, c, st.get(k))
    for i, sv in enumerate(data.get("survey", [])):
        r = 46 + i
        put(r, 1, sv.get("depth")); put(r, 2, sv.get("azimuth")); put(r, 3, sv.get("dip"))
    # 钻孔深度检查表：统一为「深度 / 丈量孔深 / 记录孔深 / 误差」四列，并美化
    from openpyxl.styles import Font as _Font, PatternFill as _Fill, \
        Alignment as _Align, Border as _Border, Side as _Side
    _thin = _Side(style="thin", color="B0B7C3")
    _border = _Border(left=_thin, right=_thin, top=_thin, bottom=_thin)
    _head_fill = _Fill("solid", fgColor="DCE6F1")
    _title_fill = _Fill("solid", fgColor="4472C4")
    _center = _Align(horizontal="center", vertical="center", wrap_text=True)

    # 标题行 57：合并 A57:D57，蓝底白字居中
    put(57, 1, "钻孔深度检查表")
    try:
        ws.merge_cells("A57:D57")
    except Exception:
        pass
    tc = ws.cell(row=57, column=1)
    tc.font = _Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
    tc.fill = _title_fill
    tc.alignment = _center
    # 表头行 58：新四列名称，浅蓝底、加粗、居中、边框
    for c, title in enumerate(["深度", "丈量孔深", "记录孔深", "误差"], start=1):
        hc = ws.cell(row=58, column=c, value=title)
        hc.font = _Font(name="微软雅黑", size=10, bold=True, color="1F3864")
        hc.fill = _head_fill
        hc.alignment = _center
        hc.border = _border
    ws.row_dimensions[57].height = 22
    ws.row_dimensions[58].height = 20
    # 数据行：居中 + 边框
    checks = data.get("depth_check", [])
    for i, dc in enumerate(checks):
        r = 59 + i
        put(r, 1, dc.get("depth")); put(r, 2, dc.get("before"))
        put(r, 3, dc.get("after")); put(r, 4, dc.get("diff"))
        for c in range(1, 5):
            cc = ws.cell(row=r, column=c)
            cc.alignment = _center
            cc.border = _border
            cc.font = _Font(name="微软雅黑", size=10)

    # ===== 数值格式：自/至/进尺/岩芯长/采取率/分层厚度/换层深度 → 两位小数 =====
    _FMT2 = "0.00"
    for r in range(4, 63):
        for c in range(7, 15):          # G~N：自 至 进尺 岩心长 回次采取率 分层采取率 分层厚度 换层深度
            ws.cell(row=r, column=c).number_format = _FMT2
        for c in (20, 21, 22, 23, 24):  # T~X：样品自/至/样长/岩心长/采取率
            ws.cell(row=r, column=c).number_format = _FMT2
    for r in range(59, 59 + max(len(checks), 0)):
        for c in (1, 2, 3):
            ws.cell(row=r, column=c).number_format = _FMT2

    # ===== 模块分区美化：表头按模块配色，一眼可辨 =====
    _head_fill2 = {
        "info": _Fill("solid", fgColor="4472C4"),   # 图序号 蓝
        "run":  _Fill("solid", fgColor="2F5597"),   # 回次/进尺 深蓝
        "layer":_Fill("solid", fgColor="548235"),   # 分层/岩性 绿
        "samp": _Fill("solid", fgColor="C55A11"),   # 样品/分析 橙
        "extra":_Fill("solid", fgColor="7030A0"),   # 补充字段 紫
    }
    _hf_font = _Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    for c0, c1, key in ((1, 5, "info"), (6, 11, "run"), (12, 17, "layer"),
                        (18, 24, "samp"), (25, 30, "extra")):
        for c in range(c0, c1 + 1):
            cell = ws.cell(row=3, column=c)
            cell.fill = _head_fill2[key]
            cell.font = _hf_font
            cell.alignment = _center
            cell.border = _border
    ws.row_dimensions[3].height = 30
    # 主表数据区边框（F~X）
    for r in range(4, 63):
        for c in range(6, 25):
            ws.cell(row=r, column=c).border = _border
    # 冻结表头与左侧图序号，横向滚动时始终可见
    ws.freeze_panes = "F4"

    # 简要列宽
    widths = {"A": 14, "B": 16, "C": 12, "D": 12, "E": 12, "F": 8, "G": 9,
              "H": 9, "I": 9, "J": 9, "K": 11, "L": 11, "M": 11, "N": 11,
              "O": 8, "P": 60, "Q": 14, "R": 12, "S": 14, "T": 9, "U": 9,
              "V": 9, "W": 9, "X": 9, "Y": 14, "Z": 12, "AA": 15,
              "AB": 15, "AC": 22, "AD": 18}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    guide = wb.create_sheet("填写说明")
    guide_rows = [
        ["钻孔柱状图计算机辅助成图系统 · 标准数据表", ""],
        ["以 ZK301.xls 为基础，仅在右侧补充柱状图需要而原表没有的字段，原表布局未改动。"],
        [],
        ["【数值格式】", "", "自/至/进尺/岩芯长/回次采取率/分层采取率/分层厚度/换层深度，统一保留两位小数；回次号、层位号为整数。"],
        ["【模块配色】", "", "表头按模块分色：蓝=图序号，深蓝=回次/进尺，绿=分层/岩性，橙=样品/分析，紫=补充字段。"],
        ["【使用提示】", "", "已冻结表头与左侧图序号，横向滚动时始终可见。"],
        [],
        ["图面字段", "表格位置", "说明"],
        ["标题/比例尺/日期/孔号/坐标", "第1~2行 F/K/N/P/R 等", "原表字段"],
        ["回次进尺/岩心长/采取率", "F~K 列", "每行一个回次，自/至为深度(m)"],
        ["分层厚度/换层深度/层位/岩性描述/图案号", "L~Q 列", "只在换层行填写"],
        ["样品编号/采样位置/样长/岩心长/采取率", "R、T~X 列", "每行一个样品"],
        ["分析编号/单次值", "Y、Z 列", "原表为空壳，现补齐"],
        ["动水位深度/读数", "AA、AB 列", "新增：图面右侧动水位变化曲线"],
        ["标志面与岩心轴夹角", "AC 列", "新增：图面标志面夹角列"],
        ["备注", "AD 列", "新增：图面备注列"],
        ["钻孔结构及封孔方法", "A~E 列（22行起）", "原表字段"],
        ["钻孔弯曲度测量", "A~C 列（44行起）", "原表字段"],
        ["孔深检查测量", "A~D 列（57行起）", "原表字段"],
        ["图签", "A~D 列（14~20行）", "原表字段"],
    ]
    for r in guide_rows:
        guide.append(r)

    os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
    wb.save(path)
    return path


def _write_workbook_v18(data: dict, path: str) -> str:
    """美化的通用模板输出：按表头文字位置回写，合并信息栏/图签/辅助表单元格。"""
    import openpyxl
    from openpyxl.styles import Font as F, PatternFill as Fill, \
        Alignment as Align, Border as Border, Side as Side

    rows = deepcopy(data.get("_rows", []))
    layout = data.get("_layout", {})
    cols = layout.get("cols", {})
    C = lambda name, default: cols.get(name, default)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = data.get("sheet", SHEET)
    for ri, row in enumerate(rows, start=1):
        for ci, v in enumerate(row, start=1):
            if v is not None and v != "":
                ws.cell(row=ri, column=ci, value=v)

    def put(r, c, v):
        ws.cell(row=r, column=c, value=v)

    h = data["header"]
    # 合并单元格必须先写值，再合并；合并范围只影响空白格
    for rng in ("B1:D1", "F1:I1", "K1:M1", "S1:T1",
                "B2:D2", "N2:O2", "P2:Q2", "R2:T2",
                "A14:E14", "B20:E20", "A22:E22",
                "A44:E44", "A58:E58"):
        try:
            ws.merge_cells(rng)
        except Exception:
            pass

    put(1, C("mine", 6), h.get("mine", ""))
    put(1, C("hole", 11), h.get("hole", ""))
    put(1, 2, h.get("open_date", ""))
    put(2, 2, h.get("end_date", ""))
    put(2, 6, "1:")
    put(2, C("scale_den", 7), _num(h.get("scale_den"), 100))
    put(2, C("azimuth", 10), h.get("azimuth", ""))
    put(2, C("dip", 12), h.get("dip", ""))
    put(2, C("x", 14), h.get("x"))
    put(2, C("y", 16), h.get("y"))
    put(2, C("z", 18), h.get("z"))
    put(4, 2, h.get("fig_from")); put(4, 3, h.get("fig_to"))
    put(4, 4, h.get("fig_no")); put(4, 5, h.get("order_no"))

    # 图签：按识别到的标签位置回写
    sign = data.get("sign", {})
    sign_pos = layout.get("sign", {})
    for label, val in sign.items():
        if label in sign_pos:
            r, c = sign_pos[label]
            put(r, c + 1, val)
        elif label in ("拟编", "审核", "制图", "总工程师", "法定代表人",
                       "单位", "顺序号", "图号", "比例尺", "日期", "资料来源"):
            for r in range(14, 21):
                for c in (1, 3):
                    if _cell(_at(rows, r, c)) == label:
                        put(r, c + 1, val)
    put(20, 2, sign.get("单位", h.get("mine", "")))

    # 图签字段顺序统一为成图图签顺序（与 ZK502 图面一致）：
    # 左栏 拟编/审核/微机制图/总工程师/法定代表人，右栏 图号/顺序号/比例尺/日期/资料来源。
    for rr, lab_l, lab_r in (
            (15, "拟编", "图号"), (16, "审核", "顺序号"),
            (17, "微机制图", "比例尺"), (18, "总工程师", "日期"),
            (19, "法定代表人", "资料来源"), (20, "单位", "")):
        put(rr, 1, lab_l)
        if lab_r:
            put(rr, 3, lab_r)
    # 值随标签位置移动（标签交换了 15/16 行，值也要跟着交换）
    put(15, 4, sign.get("图号", h.get("fig_no", "")))
    put(16, 4, sign.get("顺序号", h.get("order_no", "")))

    # 主表：回次 / 分层 / 样品
    for i, run in enumerate(data.get("runs", [])):
        r = run.get("row") or (4 + i)
        for name, key in (("run_no", "no"), ("start", "start"), ("end", "end"),
                          ("advance", "advance"), ("core", "core"),
                          ("recovery", "recovery")):
            put(r, C(name, 6 + list(("run_no", "start", "end", "advance", "core", "recovery")).index(name)), run.get(key))
    for i, ly in enumerate(data.get("layers", [])):
        r = ly.get("row") or (4 + i)
        for name, key in (("layer_recovery", "recovery"), ("thickness", "thickness"),
                          ("boundary", "boundary"), ("layer_no", "no"),
                          ("desc", "desc"), ("pattern", "pattern")):
            put(r, C(name, 12 + list(("layer_recovery", "thickness", "boundary",
                                      "layer_no", "desc", "pattern")).index(name)), ly.get(key))
    for c, title in ((25, "分析编号"), (26, "单次值"), (27, "动水位深度(m)"),
                     (28, "动水位读数(m)"), (29, "标志面与岩心轴夹角(°)"),
                     (30, "备注")):
        put(2, c, title)
    for i, sp in enumerate(data.get("samples", [])):
        r = sp.get("row") or (4 + i)
        names = ("sample_no", "analysis_no", "sample_start", "sample_end",
                 "length", "sample_core", "sample_recovery")
        for j, name in enumerate(names):
            put(r, C(name, 18 + j), sp.get("sample_no" if name == "sample_no" else
                                          ("analysis_no" if name == "analysis_no" else
                                           {"sample_start": "start", "sample_end": "end",
                                            "length": "length", "sample_core": "core",
                                            "sample_recovery": "recovery"}[name])))
        put(r, C("single_value", 26), sp.get("single_value"))
    for i in range(len(data.get("samples", [])) or len(data.get("runs", []))):
        r = data["samples"][i].get("row", 4 + i) if i < len(data.get("samples", [])) else 4 + i
        if i < len(data.get("water", [])):
            put(r, C("water_depth", 27), data["water"][i].get("depth"))
            put(r, C("water_value", 28), data["water"][i].get("value"))
        if i < len(data.get("flags", [])):
            put(r, C("angle", 29), data["flags"][i].get("angle"))
            put(r, C("remark", 30), data["flags"][i].get("remark"))

    # 钻孔结构
    for i, st in enumerate(data.get("structure", [])):
        r = 24 + i
        for c, k in ((1, "start"), (2, "end"), (3, "diameter"),
                     (4, "material"), (5, "length")):
            put(r, c, st.get(k))

    # 清掉旧版孔深检查表残留，统一放到 58 行起
    for r in range(57, 62):
        for c in range(1, 5):
            try:
                ws.cell(row=r, column=c).value = None
            except Exception:
                pass
    put(44, 1, "钻孔弯曲度测量结果表")
    for c, title in enumerate(["次序", "测量孔深(m)", "方位角(°)", "倾角(°)", "备注"], 1):
        put(45, c, title)
    for i, sv in enumerate(data.get("survey", [])):
        r = 46 + i
        put(r, 1, i + 1); put(r, 2, sv.get("depth"))
        put(r, 3, sv.get("azimuth")); put(r, 4, sv.get("dip"))
        put(r, 5, sv.get("remark", ""))
    put(58, 1, "钻孔深度检查表")
    # 与图面一致：5 列「次序 / 深度 / 丈量孔深 / 记录孔深 / 误差」
    for c, title in enumerate(["次序", "深度", "丈量孔深", "记录孔深", "误差"], 1):
        put(59, c, title)
    for i, dc in enumerate(data.get("depth_check", [])):
        r = 60 + i
        put(r, 1, i + 1)
        put(r, 2, dc.get("depth")); put(r, 3, dc.get("before"))
        put(r, 4, dc.get("after")); put(r, 5, dc.get("diff"))

    # ---------------- 美化 ----------------
    thin = Side(style="thin", color="B4BCC8")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Align(horizontal="center", vertical="center", wrap_text=True)
    title_fill = Fill("solid", fgColor="2F5597")
    head_fill = Fill("solid", fgColor="DCE6F1")
    info_fill = Fill("solid", fgColor="EDF3FA")
    white_bold = F(name="微软雅黑", size=11, bold=True, color="FFFFFF")
    dark_bold = F(name="微软雅黑", size=10, bold=True, color="1F3864")
    normal = F(name="微软雅黑", size=10)

    # 基本信息合并区
    for rng in ("B1:D1", "F1:I1", "K1:M1", "S1:T1",
                "B2:D2", "N2:O2", "P2:Q2", "R2:T2"):
        cell = ws[rng.split(":")[0]]
        cell.font = dark_bold; cell.fill = info_fill
        cell.alignment = center; cell.border = box
    for r in (1, 2):
        ws.row_dimensions[r].height = 22

    # 图签（A:E 五列，整块有横线和竖线）
    ws["A14"].font = white_bold; ws["A14"].fill = title_fill
    ws["A14"].alignment = center
    for c in range(1, 6):
        ws.cell(row=14, column=c).border = box
    for r in range(15, 21):
        for c in range(1, 6):
            cell = ws.cell(row=r, column=c)
            cell.border = box
            cell.font = dark_bold if c in (1, 3) else normal
            cell.fill = info_fill if c in (1, 3) else Fill("solid", fgColor="FFFFFF")
            cell.alignment = center
    ws.row_dimensions[14].height = 24

    # 结构表
    ws["A22"].font = white_bold; ws["A22"].fill = title_fill
    ws["A22"].alignment = center
    for c in range(1, 6):
        cell = ws.cell(row=23, column=c)
        cell.font = dark_bold; cell.fill = head_fill
        cell.alignment = center; cell.border = box
    for r in range(24, 30):
        for c in range(1, 6):
            cell = ws.cell(row=r, column=c)
            cell.font = normal; cell.alignment = center; cell.border = box

    # 两张测量表：标题 + 表头 + 12 行空白格（标题行整行也要有横线）
    for title_row, header_row, ncol, start in ((44, 45, 5, 46),
                                               (58, 59, 5, 60)):
        for c in range(1, ncol + 1):
            tc = ws.cell(row=title_row, column=c)
            tc.font = white_bold; tc.fill = title_fill; tc.alignment = center
            tc.border = box
        ws.row_dimensions[title_row].height = 20
        for c in range(1, ncol + 1):
            cell = ws.cell(row=header_row, column=c)
            cell.font = dark_bold; cell.fill = head_fill
            cell.alignment = center; cell.border = box
        ws.row_dimensions[header_row].height = 18
        for r in range(start, start + 12):
            for c in range(1, ncol + 1):
                cell = ws.cell(row=r, column=c)
                cell.font = normal; cell.alignment = center; cell.border = box

    # 主表模块配色
    module_colors = {"info": "4472C4", "run": "2F5597", "layer": "548235",
                     "samp": "C55A11", "extra": "7030A0"}
    for c0, c1, key in ((1, 5, "info"), (6, 11, "run"), (12, 17, "layer"),
                        (18, 24, "samp"), (25, 30, "extra")):
        for c in range(c0, c1 + 1):
            cell = ws.cell(row=3, column=c)
            cell.fill = Fill("solid", fgColor=module_colors[key])
            cell.font = F(name="微软雅黑", size=10, bold=True, color="FFFFFF")
            cell.alignment = center; cell.border = box
    ws.row_dimensions[3].height = 30
    # 数据区按模块加极浅底色，和表头深一档配色呼应，一眼可辨模块。
    module_tints = {"info": "EEF3FA", "run": "EAF1FA", "layer": "EDF5EA",
                    "samp": "FDF1E9", "extra": "F3ECF8"}
    for c0, c1, key in ((1, 5, "info"), (6, 11, "run"), (12, 17, "layer"),
                        (18, 24, "samp"), (25, 30, "extra")):
        for r in range(4, 63):
            for c in range(c0, c1 + 1):
                ws.cell(row=r, column=c).fill = Fill(
                    "solid", fgColor=module_tints[key])
    # 主表数据区：A~AD 全部列都要有横线/竖线（此前只给 F~X 画了边框，
    # 导致图序号、样品补充字段整片没有横线）。
    for r in range(3, 63):
        for c in range(1, 31):
            cell = ws.cell(row=r, column=c)
            cell.border = box
            if r >= 4:
                cell.font = normal
    for c in (16,):
        for r in range(4, 63):
            ws.cell(row=r, column=c).alignment = Align(
                horizontal="left", vertical="center", wrap_text=True)
    ws.freeze_panes = "F4"

    # 两位小数
    fmt = "0.00"
    for r in range(4, 63):
        for c in (7, 8, 9, 10, 11, 12, 13, 14, 20, 21, 22, 23, 24):
            ws.cell(row=r, column=c).number_format = fmt
    for r in range(60, 72):
        for c in (2, 3, 4):   # 次序列(1)为整数，深度/丈量/记录两位小数
            ws.cell(row=r, column=c).number_format = fmt

    # ---- 自适应列宽 / 行高 ----
    # 按每列实际内容（中文按 2 个字符宽）计算，保证文字不被截断；
    # 岩性描述列单独按文字量放大并换行，图签/测量表行高按需要增高。
    import math
    from openpyxl.utils import get_column_letter as _L

    def _dw(v):
        """单元格显示宽度：中文/全角算 2，其余算 1。"""
        s = "" if v is None else str(v)
        return sum(2 if ord(ch) > 127 else 1 for ch in s)

    # 基础最小宽度：紧凑版——数值列收紧、描述列按内容但不过宽
    min_w = {"A": 10, "B": 11, "C": 10, "D": 10, "E": 11, "F": 7, "G": 8,
             "H": 8, "I": 8, "J": 8, "K": 9, "L": 9, "M": 9, "N": 9,
             "O": 7, "P": 34, "Q": 10, "R": 10, "S": 12, "T": 8, "U": 8,
             "V": 8, "W": 8, "X": 8, "Y": 12, "Z": 10, "AA": 13,
             "AB": 13, "AC": 18, "AD": 15}
    merged_first = {rng.split(":")[0] for rng in (
        "B1:D1", "F1:I1", "K1:M1", "S1:T1", "B2:D2", "N2:O2", "P2:Q2",
        "R2:T2", "A14:E14", "B20:E20", "A22:E22", "A44:E44", "A58:E58")}
    max_row = max(ws.max_row, 72)
    for col in range(1, 31):
        letter = _L(col)
        need = min_w.get(letter, 9)
        for r in range(1, max_row + 1):
            cell = ws.cell(row=r, column=col)
            if cell.value in (None, ""):
                continue
            w = _dw(cell.value) + 2
            # 合并单元格：宽度由整段共同承担，首格文字不该撑爆单列
            if "%s%d" % (letter, r) in merged_first or cell.__class__.__name__ == "MergedCell":
                w = min(w, 13)
            # 数值列保持紧凑；一般文字列不超过 20；只有描述/长文本列
            #（P、AC、AD）按内容放宽，避免整张表被一个坐标值撑爆。
            if col in (7, 8, 9, 10, 11, 12, 13, 14, 20, 21, 22, 23, 24):
                w = min(w, 12)
            elif col not in (16, 29, 30):
                w = min(w, 20)
            need = max(need, min(w, 60))
        # 描述列硬上限：长文本靠换行解决，不让整张表被撑宽（紧凑版）
        if letter == "P":
            need = min(need, 34)
        ws.column_dimensions[letter].width = need

    def _row_height(r, cols, base=18):
        need = base
        for c in cols:
            v = ws.cell(row=r, column=c).value
            if v in (None, ""):
                continue
            cw = ws.column_dimensions[_L(c)].width or 10
            lines = max(1, math.ceil(_dw(v) / max(6, cw)))
            need = max(need, 14 * lines + 4)
        ws.row_dimensions[r].height = min(90, need)

    n_run = min(len(data.get("runs", [])), 39)
    for r in range(4, 4 + max(n_run, 1)):
        _row_height(r, range(6, 25))
    for r in range(24, 30):
        _row_height(r, range(1, 6))
    # 辅助表数据行只按本表列数计算，行高统一且不过高
    for start, ncol in ((46, 5), (60, 5)):
        for r in range(start, start + 12):
            _row_height(r, range(1, ncol + 1), base=18)

    guide = wb.create_sheet("填写说明")
    for row in [
        ["钻孔柱状图计算机辅助成图系统 · 标准数据表", ""],
        ["软件按【表头文字】识别字段，不绑定某个固定文件；同类表格可直接导入。"],
        [],
        ["【基本信息】", "", "日期、孔号、坐标等按标签右侧单元格取值；合并单元格只填左上角。"],
        ["【比例尺】", "", "在“比例尺分母”填 100/200/500…，出图与导出工程自动按该比例尺换算。"],
        ["【数值格式】", "", "自/至/进尺/岩芯长/采取率/分层厚度/换层深度统一两位小数。"],
        ["【模块配色】", "", "蓝=图序号，深蓝=回次，绿=分层岩性，橙=样品，紫=补充字段。"],
        ["【辅助表】", "", "弯曲度测量表与孔深检查表按实际填写行数自动补齐图面表格。"],
        [],
        ["图面字段", "表格位置", "说明"],
        ["标题/比例尺/日期/孔号/坐标", "第1~2行", "按标签文字自动识别"],
        ["回次/分层/样品", "第3行表头起", "按表头文字识别列，列顺序可变"],
        ["钻孔结构", "A22:E29", "自/至/孔径/封孔材料/长度"],
        ["钻孔弯曲度测量", "A44:E57", "按实际次数填写，图面自动补齐"],
        ["孔深检查测量", "A58:E70", "次序/深度/丈量孔深/记录孔深/误差，按次数补齐"],
        ["图签", "A14:D20", "拟编/审核/制图/总工程师/法定代表人/单位等"],
    ]:
        guide.append(row)
    for r in range(1, 5):
        guide.cell(row=r, column=1).font = F(name="微软雅黑", size=11, bold=True,
                                             color="1F3864")

    os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
    wb.save(path)
    return path


# 模块配色常量：（深色, 表头浅色, 数据底色）
_MOD_COLORS = {
    "info":   ("203864", "D9E2F0", "EAF0F8"),   # 基本信息/图序号 藏蓝
    "run":    ("2E75B6", "D6E6F6", "EAF2FB"),   # 回次进尺 蓝
    "layer":  ("538135", "DDEBD6", "EDF5EA"),   # 分层岩性 绿
    "samp":   ("C55A11", "F9E2CC", "FCF0E4"),   # 样品分析 橙
    "extra":  ("7030A0", "E6D9F2", "F3ECF9"),   # 补充字段 紫
    "sign":   ("44546A", "DAE0EA", "EBEFF4"),   # 图签 蓝灰
    "struct": ("0E7C7B", "D2EBEA", "E5F3F2"),   # 钻孔结构 青
    "survey": ("9C5700", "F3E1C6", "FAF1E2"),   # 弯曲度测量 棕
    "check":  ("C00000", "F5DADA", "FAEAEA"),   # 孔深检查测量 红
}

# 新版式固定行号
R_TITLE, R_INFO, R_COORD, R_FIGVAL = 1, 2, 3, 4

# ---------------------------------------------------------------------------
# 版式（2026-12-06 大改）：完全对齐原始钻孔数据输入表（ZK502.xls「输入」版式）。
#   r1     开孔日期|值   矿段名|值   钻孔编号|值   孔口座标 X Y H（标签行）
#   r2     终孔日期|值   比例尺 1:|值   开孔方位角|值   开孔倾角|值   X Y H 值   分析编号 单次值
#   r3     图序号 自 至 图号 顺序号 │ 回次 自 至 进尺 岩心长 回次采取率 分层采取率
#          分层厚度 换层深度 │ 层号 岩性描述 采样位置 样号 │ 自 至 样长 岩心长 │
#          动水位深度 动水位读数 │ 夹角 备注
#   r4~    数据：回次 / 分层 / 样品 / 动水位 同排混填（与原表一致）
#   r14~20 总图签（A~E 列，与数据行并行，同原表）
#   r22起  钻孔弯曲测量表 / r28起 钻孔深度检查表 / r34起 钻孔结构及封孔方法（均在 A~E 列）
# 软件解析按表头/标签文字定位，与原表列位天然兼容。
# ---------------------------------------------------------------------------
SIGN_R0 = 14          # 总图签标题行
STRUCT_R0 = 22        # 钻孔结构标题行


def write_workbook(data: dict, path: str) -> str:
    """按原始输入表版式输出模板（同 ZK502.xls），仅保留浅色表头便于辨区。"""
    import openpyxl
    from openpyxl.styles import Font as F, PatternFill as Fill, \
        Alignment as Align, Border as Border, Side as Side

    h = data.get("header", {})
    sign = data.get("sign", {})
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET
    guide = wb.create_sheet("填写说明")
    # 隐藏标识工作表：软件据此判断是否为内置标准数据表，其他模板无法伪造。
    mark = wb.create_sheet(MARK_SHEET)
    mark["A1"] = MARK_TOKEN
    mark["A2"] = MARK_FIELD
    mark["B2"] = MARK_VALUE
    mark.sheet_state = "hidden"

    thin = Side(style="thin", color="7F7F7F")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Align(horizontal="center", vertical="center", wrap_text=True)
    left = Align(horizontal="left", vertical="center", wrap_text=True)

    # 各模块表头浅色底（只在表头行着色，数据区白底，保持版面干净）
    HDR_FILL = {"info": "DCE6F1", "run": "DDEBF7", "layer": "E2EFDA",
                "samp": "FCE4D6", "extra": "E4DFEC", "sign": "D6DCE4",
                "struct": "DAEEF3", "survey": "FDE9D9", "check": "F2DCDB"}

    def put(r, c, v=None, bold=False, bg=None, align=center, border=True,
            size=11, fmt=None):
        cell = ws.cell(row=r, column=c)
        if v not in (None, ""):
            cell.value = v
        cell.font = F(name="宋体", size=size, bold=bold)
        cell.alignment = align
        if border:
            cell.border = box
        if bg:
            cell.fill = Fill("solid", fgColor=bg)
        if fmt:
            cell.number_format = fmt
        return cell

    def label(r, c, t, key="info"):
        return put(r, c, t, bold=True, bg=HDR_FILL[key])

    def _dw(v):
        return sum(2 if ord(ch) > 127 else 1 for ch in str(v))

    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 24
    ws.row_dimensions[3].height = 30

    # ------------------------------------------------------ 1~2 行 基本信息区
    label(1, 1, "开孔日期")
    put(1, 2, h.get("open_date"))
    label(1, 5, "矿段名")
    ws.merge_cells(start_row=1, start_column=6, end_row=1, end_column=9)
    put(1, 6, h.get("mine"), align=left)
    label(1, 10, "钻孔编号")
    put(1, 11, h.get("hole"))
    label(1, 14, "孔口座标")
    label(1, 15, "X")
    label(1, 16, "Y")
    label(1, 18, "H")

    label(2, 1, "终孔日期")
    put(2, 2, h.get("end_date"))
    label(2, 5, "比例尺")
    put(2, 6, "1:")
    put(2, 7, h.get("scale_den"), fmt="0")
    label(2, 8, "开孔方位角")
    put(2, 9, h.get("azimuth"))
    label(2, 11, "开孔倾角")
    put(2, 12, h.get("dip"))
    put(2, 14, h.get("x"), fmt="0.00")
    put(2, 16, h.get("y"), fmt="0.00")
    put(2, 18, h.get("z"), fmt="0.00")
    label(2, 23, "分析编号", key="samp")
    label(2, 24, "单次值", key="samp")

    # ------------------------------------------------------------- 3 行 表头
    # 已删除原 S(19)、X(24) 两条完全空白的间隔列，20 之后列号整体左移。
    for c, t, k in ((1, "图序号", "info"), (2, "自", "info"), (3, "至", "info"),
                    (4, "图号", "info"), (5, "顺序号", "info")):
        label(3, c, t, k)
    for c, t, k in ((6, "回次", "run"), (7, "自", "run"), (8, "至", "run"),
                    (9, "进尺", "run"), (10, "岩心长", "run"),
                    (11, "回次采取率", "run"), (12, "分层采取率", "layer"),
                    (13, "分层厚度", "layer"), (14, "换层深度", "layer"),
                    (15, "层号", "layer"), (16, "岩性描述", "layer")):
        label(3, c, t, k)
    for c, t in ((17, "采样位置"), (18, "样号"), (19, "自"), (20, "至"),
                 (21, "样长"), (22, "岩心长")):
        label(3, c, t, "samp")
    for c, t in ((25, "动水位深度"), (26, "动水位读数"), (27, "夹角"),
                 (28, "备注")):
        label(3, c, t, "extra")

    # ------------------------------------------------------------- 4 行起数据
    runs = data.get("runs", [])
    layers = data.get("layers", [])
    samples = data.get("samples", [])
    waters = data.get("water", [])
    flags = data.get("flags", [])
    n_row = max(len(runs), len(layers), len(samples), len(waters),
                len(flags), 1)
    P_W = 36
    for i in range(n_row):
        r = 4 + i
        run = runs[i] if i < len(runs) else None
        ly = layers[i] if i < len(layers) else None
        sp = samples[i] if i < len(samples) else None
        wt = waters[i] if i < len(waters) else None
        fl = flags[i] if i < len(flags) else None
        if run:
            put(r, 6, int(run.get("no") or 0))
            for c, k in ((7, "start"), (8, "end"), (9, "advance"),
                         (10, "core"), (11, "recovery")):
                put(r, c, run.get(k), fmt="0.00")
        if ly:
            for c, k in ((12, "recovery"), (13, "thickness"),
                         (14, "boundary")):
                put(r, c, ly.get(k), fmt="0.00")
            put(r, 15, ly.get("no"))
            put(r, 16, ly.get("desc"), align=left)
        if sp:
            put(r, 18, sp.get("no"))
            for c, k in ((19, "start"), (20, "end"), (21, "length"),
                         (22, "core")):
                put(r, c, sp.get(k), fmt="0.00")
            put(r, 23, sp.get("analysis_no"))
            put(r, 24, sp.get("single_value"))
        if wt:
            put(r, 25, wt.get("depth"), fmt="0.00")
            put(r, 26, wt.get("value"), fmt="0.00")
        if fl:
            put(r, 27, fl.get("angle"))
            put(r, 28, fl.get("remark"))
        # 行高统一：每行大致相同，仅空白行略矮，便于逐行核对与编辑。
        # 行高只影响显示，不影响软件按单元格值解析数据。
        ws.row_dimensions[r].height = 22

    # 主数据网格画边框（含空格，形成完整表格）
    for r in range(4, 4 + n_row):
        for c in range(6, 29):
            cell = ws.cell(row=r, column=c)
            if cell.border != box:
                cell.border = box

    # 图序号值（第 4 行 A~E）
    put(4, 1, 1)
    put(4, 2, h.get("fig_from"), fmt="0.00")
    put(4, 3, h.get("fig_to"), fmt="0.00")
    put(4, 4, h.get("fig_no"))
    put(4, 5, h.get("order_no"))
    for c in range(1, 6):
        cell = ws.cell(row=4, column=c)
        cell.border = box

    # --------------------------------------------------- 14~20 行 总图签
    ws.merge_cells(start_row=SIGN_R0, start_column=1,
                   end_row=SIGN_R0, end_column=5)
    for c in range(1, 6):
        cell = ws.cell(row=SIGN_R0, column=c)
        cell.fill = Fill("solid", fgColor=HDR_FILL["sign"])
        cell.border = box
    lead = ws.cell(row=SIGN_R0, column=1)
    lead.value = "总图签"
    lead.font = F(name="宋体", size=11, bold=True)
    lead.alignment = center
    ws.row_dimensions[SIGN_R0].height = 22
    sign_rows = [("拟编", "顺序号"), ("审核", "图号"), ("制图", "比例尺"),
                 ("总工程师", "日期"), ("法定代表人", "资料来源")]
    for i, (l1, l2) in enumerate(sign_rows):
        r = SIGN_R0 + 1 + i
        label(r, 1, l1, "sign")
        put(r, 2, sign.get(l1))
        label(r, 3, l2, "sign")
        put(r, 4, sign.get(l2))
        ws.row_dimensions[r].height = 20
    r = SIGN_R0 + 6
    label(r, 1, "单位", "sign")
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
    put(r, 2, sign.get("单位"), align=left)
    ws.row_dimensions[r].height = 20

    # ---------------------------- 上方空白区 A~E 列 钻孔结构及封孔方法（r34 起）
    # 与两张测量表一起集中在上方；A~E 列 r33 以后空白，主表数据在 F~W 列。
    struct_r0 = 34
    label(struct_r0, 1, "钻孔结构", "struct")
    ws.merge_cells(start_row=struct_r0, start_column=2,
                   end_row=struct_r0, end_column=5)
    put(struct_r0, 2, "封孔材料:  1.水泥   2.砂砾   3.黏土", align=left)
    ws.row_dimensions[struct_r0].height = 22
    for c, t in ((1, "自"), (2, "至"), (3, "孔径"), (4, "封孔材料"),
                 (5, "封孔长度")):
        label(struct_r0 + 1, c, t, "struct")
    ws.row_dimensions[struct_r0 + 1].height = 22
    structure = data.get("structure", [])[:12]
    for i, st in enumerate(structure):
        r = struct_r0 + 2 + i
        for c, k in ((1, "start"), (2, "end"), (3, "diameter")):
            put(r, c, st.get(k), fmt="0.00")
        mat = st.get("material")
        put(r, 4, int(mat) if isinstance(mat, float) and mat == int(mat)
            else mat)
        put(r, 5, st.get("length"), fmt="0.00")
        ws.row_dimensions[r].height = 20

    # ------------------------------------- 上方空白区 A~E 列 钻孔弯曲测量表
    # 两表固定在图签下方（第22/28行），不再随数据行数下移；数据区在 F~W 列，
    # A~E 列上方空白，正好容纳两表。照 2表.MPJ：5 列、名称行+表头行+单位行。
    r1 = 22
    ws.merge_cells(start_row=r1, start_column=1, end_row=r1, end_column=5)
    label(r1, 1, "钻孔弯曲测量表", "survey")
    for c in (2, 3, 4, 5):
        ws.cell(row=r1, column=c).fill = \
            Fill("solid", fgColor=HDR_FILL["survey"])
        ws.cell(row=r1, column=c).border = box
    ws.row_dimensions[r1].height = 22
    for c, t in ((1, "次序"), (2, "测量孔深"), (3, "方位角"),
                 (4, "倾角"), (5, "备注")):
        label(r1 + 1, c, t, "survey")
    ws.row_dimensions[r1 + 1].height = 22
    for c, t in ((1, ""), (2, "(m)"), (3, "(度)"), (4, "(度)"), (5, "")):
        put(r1 + 2, c, t, bg=HDR_FILL["survey"])
    ws.row_dimensions[r1 + 2].height = 20
    survey = data.get("survey", [])[:15]
    for i, sv in enumerate(survey):
        r = r1 + 3 + i
        put(r, 1, i + 1)
        put(r, 2, sv.get("depth"), fmt="0.00")
        put(r, 3, sv.get("azimuth"))
        put(r, 4, sv.get("dip"))
        put(r, 5, sv.get("remark"))
        ws.row_dimensions[r].height = 20

    # ------------------------------------- 上方空白区 A~E 列 钻孔深度检查表
    r2 = 28
    ws.merge_cells(start_row=r2, start_column=1, end_row=r2, end_column=5)
    label(r2, 1, "钻孔深度检查表", "check")
    for c in (2, 3, 4, 5):
        ws.cell(row=r2, column=c).fill = \
            Fill("solid", fgColor=HDR_FILL["check"])
        ws.cell(row=r2, column=c).border = box
    ws.row_dimensions[r2].height = 22
    for c, t in ((1, "次序"), (2, "测量孔深"), (3, "记录孔深"),
                 (4, "误差"), (5, "备注")):
        label(r2 + 1, c, t, "check")
    ws.row_dimensions[r2 + 1].height = 22
    for c, t in ((1, ""), (2, "(m)"), (3, "(m)"), (4, "(m)"), (5, "")):
        put(r2 + 2, c, t, bg=HDR_FILL["check"])
    ws.row_dimensions[r2 + 2].height = 20
    checks = data.get("depth_check", [])[:15]
    for i, dc in enumerate(checks):
        r = r2 + 3 + i
        second = dc.get("after")
        if second is None or second == "":
            second = dc.get("before")
        put(r, 1, i + 1)
        put(r, 2, dc.get("depth"), fmt="0.00")
        put(r, 3, second, fmt="0.00")
        put(r, 4, dc.get("diff"))
        put(r, 5, dc.get("remark"))
        ws.row_dimensions[r].height = 20

    # ------------------------------------------------------------- 列宽/视图
    # 已删除原 S/X 空白间隔列：样品区自 19 列起，动水位/夹角/备注顺延到 25~28。
    widths = {"A": 14, "B": 14, "C": 13, "D": 13, "E": 14, "F": 6.5,
              "G": 8, "H": 8, "I": 8, "J": 8.5, "K": 10.5, "L": 11,
              "M": 10.5, "N": 10.5, "O": 7, "P": P_W, "Q": 10, "R": 11,
              "S": 9, "T": 9, "U": 8, "V": 8.5, "W": 12,
              "X": 10, "Y": 11, "Z": 12, "AA": 8, "AB": 12}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A4"

    # ------------------------------------------------------------- 填写说明
    guide.column_dimensions["A"].width = 24
    guide.column_dimensions["B"].width = 78
    rows = [
        ["钻孔柱状图计算机辅助成图系统 · 标准数据表（v2.2）", ""],
        [],
        ["版式说明", "本表为软件内置标准数据表，已删除无数据的空白间隔列"],
        ["第1~2行", "开孔/终孔日期、矿段名、钻孔编号、比例尺、开孔方位角/倾角、孔口座标X/Y/H"],
        ["第3行", "表头：图序号 + 回次进尺（F~K）+ 分层（L~P）+ 样品（Q~V）+ 补充（W~AB）"],
        ["第4行起", "数据区：回次/分层/样品/动水位按行混填（与原表一致）"],
        ["第14~20行", "总图签（A~E列）：拟编/审核/制图/总工程师/法定代表人/单位及顺序号/图号等"],
        ["第22行起 A~E列", "钻孔弯曲测量表（次序/测量孔深(m)/方位角(度)/倾角(度)/备注），名称行+单位行+数据行"],
        ["第28行起 A~E列", "钻孔深度检查表（次序/测量孔深(m)/记录孔深(m)/误差(m)/备注），名称行+单位行+数据行"],
        ["第34行起 A~E列", "钻孔结构及封孔方法（自/至/孔径/封孔材料/封孔长度）"],
        [],
        ["【填写规则】", ""],
        ["1", "仅本模板可被软件读取：内含隐藏标识工作表，其他表格一律不支持导入。"],
        ["2", "软件按表头/标签文字识别；请勿删除表头行或更改表头文字。"],
        ["3", "数值保留两位小数；岩性描述写在 P 列；行高统一，仅影响显示不影响读取。"],
        ["4", "辅助表按实际行数填写，空白行会被忽略；颜色仅用于表头辨区，可忽略。"],
    ]
    for row in rows:
        guide.append(row)
    guide.cell(row=1, column=1).font = F(name="宋体", size=13, bold=True,
                                         color="1F3864")
    guide.cell(row=3, column=1).font = F(name="宋体", size=11, bold=True)

    os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
    wb.save(path)
    return path
