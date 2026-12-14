# -*- coding: utf-8 -*-
"""表头别名：让用户在数据表里改列名后，软件仍能按新名称识别字段。

每个字段维护一组「可识别名称」= 内置默认关键词 + 用户自定义别名。
自定义别名保存在程序目录的「软件配置.ini」[表头别名] 段，键为字段 key，
多个名称用逗号 / 顿号 / 分号分隔。用户改了模板列名后，把新列名填进对应
字段即可，无需改动内部逻辑，也不影响未改名的内置模板。
"""
from __future__ import annotations

import os
import sys

# (key, 显示名, 默认关键词, 分组)
FIELDS = [
    # ---- 主表：回次进尺与分层 ----
    ("run_no", "回次号", ["回次号", "回次"], "主表·回次分层"),
    ("start", "自（起始深度）", ["自", "开始", "起"], "主表·回次分层"),
    ("end", "至（终止深度）", ["至", "止", "结束", "终"], "主表·回次分层"),
    ("advance", "进尺", ["进尺"], "主表·回次分层"),
    ("core", "岩矿心长", ["岩矿心长", "岩芯长", "岩心长"], "主表·回次分层"),
    ("recovery", "回次采取率", ["回次采取率", "RQD"], "主表·回次分层"),
    ("layer_recovery", "分层采取率", ["分层采取率"], "主表·回次分层"),
    ("thickness", "分层厚度", ["分层厚度"], "主表·回次分层"),
    ("boundary", "换层深度", ["换层深度"], "主表·回次分层"),
    ("layer_no", "层位", ["层位"], "主表·回次分层"),
    ("desc", "岩性描述", ["岩性描述"], "主表·回次分层"),
    ("pattern", "图案号", ["图案号", "填充色"], "主表·回次分层"),
    # ---- 主表：样品及分析 ----
    ("sample_no", "样品编号", ["样号", "样品编号", "样品号"], "主表·样品分析"),
    ("sample_start", "样品自", ["自", "开始"], "主表·样品分析"),
    ("sample_end", "样品至", ["至", "结束"], "主表·样品分析"),
    ("length", "样长", ["样长"], "主表·样品分析"),
    ("sample_core", "样品岩矿心长", ["岩矿心长", "岩芯长", "岩心长"], "主表·样品分析"),
    ("sample_recovery", "样品采取率", ["采取率"], "主表·样品分析"),
    ("analysis_no", "分析编号", ["分析编号"], "主表·样品分析"),
    ("single_value", "单次值", ["单次值"], "主表·样品分析"),
    # ---- 主表：补充字段 ----
    ("water_depth", "动水位深度", ["动水位深度"], "主表·补充字段"),
    ("water_value", "动水位读数", ["动水位读数", "动水位值"], "主表·补充字段"),
    ("angle", "夹角", ["夹角"], "主表·补充字段"),
    ("remark", "备注", ["备注"], "主表·补充字段"),
    # ---- 基本信息标签 ----
    ("mine", "矿段名", ["矿段名", "矿区", "工程名称"], "基本信息"),
    ("hole", "钻孔编号", ["钻孔编号", "孔号", "工程编号", "孔深编号"], "基本信息"),
    ("open_date", "开孔日期", ["开孔日期", "开工日期"], "基本信息"),
    ("end_date", "终孔日期", ["终孔日期", "完工日期"], "基本信息"),
    ("scale", "比例尺", ["比例尺"], "基本信息"),
    ("azimuth", "开孔方位角", ["开孔方位角", "方位角"], "基本信息"),
    ("dip", "开孔倾角", ["开孔倾角", "倾角"], "基本信息"),
    ("fig", "图序号", ["图序号", "图号序号"], "基本信息"),
    ("fig_no", "图号", ["图号"], "基本信息"),
    ("order_no", "顺序号", ["顺序号"], "基本信息"),
    # ---- 辅助表 ----
    ("structure", "钻孔结构表标题", ["钻孔结构", "封孔方法"], "辅助表"),
    ("diameter", "孔径", ["孔径"], "辅助表"),
    ("material", "封孔材料", ["封孔材料"], "辅助表"),
    ("seal_length", "封孔长度", ["封孔长度"], "辅助表"),
    ("survey", "钻孔弯曲度表标题", ["钻孔弯曲", "测斜"], "辅助表"),
    ("survey_depth", "测点深度", ["测量孔深", "测点深度", "深度", "孔深"], "辅助表"),
    ("survey_order", "次序", ["次序", "序号"], "辅助表"),
    ("depth_check", "孔深检查表标题", ["孔深检查", "深度检查", "孔深丈量"], "辅助表"),
]

DEFAULTS = {k: list(v) for k, _n, v, _g in FIELDS}
LABELS = {k: n for k, n, _v, _g in FIELDS}
GROUPS = []
for _k, _n, _v, _g in FIELDS:
    if _g not in GROUPS:
        GROUPS.append(_g)

SECTION = "表头别名"


def config_path() -> str:
    """配置文件放在程序目录（打包后为 exe 同目录）。"""
    if getattr(sys, "frozen", False):
        base = os.path.dirname(sys.executable)
    else:
        base = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, "软件配置.ini")


def _split(value):
    if not value:
        return []
    parts = []
    for token in str(value).replace("、", ",").replace("；", ",").replace(";",
                                                                       ",").split(","):
        t = token.strip()
        if t and t not in parts:
            parts.append(t)
    return parts


def load() -> dict:
    """读取用户自定义别名：{key: [名称, ...]}。"""
    out = {}
    try:
        import configparser
        cp = configparser.ConfigParser()
        cp.read(config_path(), encoding="utf-8")
        if cp.has_section(SECTION):
            for key, value in cp.items(SECTION):
                out[key] = _split(value)
    except Exception:
        pass
    return out


def save(custom: dict):
    """保存用户自定义别名。传入 {key: 名称列表/字符串}。"""
    import configparser
    cp = configparser.ConfigParser()
    cp.read(config_path(), encoding="utf-8")
    if cp.has_section(SECTION):
        cp.remove_section(SECTION)
    cp.add_section(SECTION)
    for key, value in custom.items():
        names = _split(value) if isinstance(value, str) else [str(x).strip() for x in value]
        names = [n for n in names if n]
        if names:
            cp.set(SECTION, key, "、".join(names))
    with open(config_path(), "w", encoding="utf-8") as f:
        cp.write(f)


def aliases(key: str) -> list:
    """返回某字段的全部可识别名称（默认 + 用户自定义，去重）。"""
    custom = load().get(key, [])
    out = []
    for k in list(DEFAULTS.get(key, [])) + list(custom):
        if k and k not in out:
            out.append(k)
    return out


def custom_text(key: str) -> str:
    """返回某字段当前自定义别名文本（用于设置窗口回显）。"""
    return "、".join(load().get(key, []))
