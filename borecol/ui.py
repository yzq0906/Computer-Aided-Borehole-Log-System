# -*- coding: utf-8 -*-
"""钻孔柱状图计算机辅助成图系统 —— 主界面。

界面采用专业成图 / GIS 软件布局：
标题栏 + 菜单栏 + 标准工具栏 + 图面工具栏 + 工程浏览器 + 图面显示窗口
+ 数据维护面板 + 命令行 + 状态栏。
全部术语与 ZK502 图面注记保持一致，全中文。
"""
from __future__ import annotations

import os
import subprocess
import sys
import threading
import traceback
from tkinter import (BOTTOM, E, END, HORIZONTAL, LEFT, RIGHT, TOP, VERTICAL, W, X, Y,
                     BOTH, Canvas, Entry, Frame, Label, Menu, Scrollbar, StringVar,
                     Tk, Toplevel, filedialog, messagebox, ttk)

from PIL import Image, ImageDraw, ImageFont, ImageTk

from . import chart as CH, excel_io, headers as HD, render as RN, updater as UP


def _set_app_user_model_id():
    """显式声明应用标识，使 Windows 任务栏使用本软件图标并统一分组。

    未设置时，Tk 程序在任务栏可能显示默认的 Python/Tk 图标，或把各窗口
    拆成不同分组；显式标识后任务栏按钮与窗口左上角图标保持一致。
    """
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
            "GeologyHub.BoreholeLogSystem.1")
    except Exception:
        pass


_set_app_user_model_id()

APP_NAME = "钻孔柱状图计算机辅助成图系统"
APP_VER = UP.CURRENT_VERSION
APP_TITLE = ""          # 不使用英文副标题（界面全中文）
REPO_URL = UP.REPO_URL

# 传统工程软件朴素灰配色（去装饰、去渐变）
BG = "#f0f0f0"
BAR = "#d9d9d9"
CAPTION = "#2f3f52"
CAPTION2 = "#2f3f52"
GROUP = "#f4f4f4"
LINE = "#a0a0a0"
FG = "#1c2732"
MUTED = "#596675"
SEL = "#3a5a78"
WHITE = "#ffffff"
HOVER = "#e6e6e6"

# 传统中文界面字体：正文宋体、标题黑体
F_TITLE = ("黑体", 16, "bold")
F_SUB = ("宋体", 11)
F_BODY = ("宋体", 12)
F_SMALL = ("宋体", 11)
F_HEAD = ("黑体", 12, "bold")
F_VAL = ("黑体", 14, "bold")

# 默认术语（ZK502 图面原文）
COL_CN = {
    "no": "序号", "start": "自(m)", "end": "至(m)", "advance": "进尺(m)",
    "core": "岩矿心长(m)", "recovery": "采取率(%)", "boundary": "换层深度(m)",
    "thickness": "分层厚度(m)", "pattern": "层位", "desc": "岩性描述",
    "analysis_no": "分析编号", "single_value": "单次值",
    "diameter": "孔径(mm)", "material": "封孔材料", "length": "封孔长度(m)",
    "depth": "测点深度(m)", "azimuth": "方位角(°)", "dip": "倾角(°)",
    "before": "丈量孔深(m)", "after": "记录孔深(m)", "diff": "误差(m)",
    "water_value": "动水位读数(m)",
    "angle": "标志面与岩心轴的夹角(°)",
    "remark": "备注",
}

# 各数据表专用表头（按图面栏目名称）
TREE_LABELS = {
    "runs": {"no": "回次", "core": "岩矿心长(m)", "recovery": "回次采取率(%)"},
    "layers": {"no": "层位", "boundary": "换层深度(m)",
               "recovery": "分层采取率(%)", "pattern": "柱状图"},
    "samples": {"no": "样品编号", "core": "岩矿心长(m)", "recovery": "采取率(%)",
                "analysis_no": "分析编号", "single_value": "单次值"},
    "extra": {"depth": "深度(m)", "water_value": "动水位读数(m)"},
    "structure": {"diameter": "孔径(mm)", "material": "封孔材料"},
    "survey": {"depth": "测点深度(m)", "azimuth": "方位角(°)", "dip": "倾角(°)"},
    "depth_check": {"depth": "测量孔深(m)", "before": "丈量孔深(m)",
                    "after": "记录孔深(m)", "diff": "误差(m)"},
}

TABS = ["钻孔基本信息", "回次进尺与分层", "样品及分析", "结构与测量", "图签"]
TAB_ICON = ["basic", "table", "sample", "structure", "sign"]


def _res(rel):
    if getattr(sys, "frozen", False):
        base = getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
    else:
        base = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, rel)


def _set_window_icon(win):
    """给任意顶层窗口设置软件图标（含各对话框左上角与任务栏按钮）。"""
    try:
        path = _res(os.path.join("assets", "icon.ico"))
        win.iconbitmap(path)                    # 本窗口标题栏
        win.iconbitmap(default=path)            # 同类窗口/任务栏默认图标
    except Exception:
        pass


def _apply_dpi_scaling(win):
    """高 DPI 感知：按当前窗口所在显示器的 DPI 设置 Tk 缩放比例。

    进程已在 main.py 中声明 Per-Monitor DPI Awareness V2；这里在窗口级
    读取实际 DPI，避免 150%/200% 缩放下文字发虚。返回当前缩放比例。
    """
    try:
        import ctypes
        try:
            hwnd = int(win.winfo_id())
        except Exception:
            hwnd = 0
        u = ctypes.windll.user32
        dpi = u.GetDpiForWindow(hwnd) if hwnd else 0
        if not dpi:
            dpi = u.GetDpiForSystem()
        scale = max(1.0, min(2.5, float(dpi) / 96.0))
        cur = float(win.tk.call("tk", "scaling"))
        if abs(cur - scale) > 0.001:
            win.tk.call("tk", "scaling", scale)
        return scale
    except Exception:
        return None


def _center_window(win, parent=None):
    """把对话框居中于父窗口（或屏幕），传统软件的规整做法。"""
    win.update_idletasks()
    w, h = win.winfo_width(), win.winfo_height()
    try:
        if parent is not None:
            px, py = parent.winfo_x(), parent.winfo_y()
            pw, ph = parent.winfo_width(), parent.winfo_height()
        else:
            px, py = 0, 0
            pw, ph = win.winfo_screenwidth(), win.winfo_screenheight()
        x = px + (pw - w) // 2
        y = py + (ph - h) // 2
        win.geometry("+%d+%d" % (max(0, x), max(0, y)))
    except Exception:
        pass


def _pil_font(size):
    for p in ("C:/Windows/Fonts/arial.ttf", "arial.ttf"):
        try:
            return ImageFont.truetype(p, size)
        except Exception:
            pass
    return ImageFont.load_default()


def _make_icon(key, size=16, color=SEL):
    """简洁线段小图标，传统工具栏风格，不使用彩色大图标或表情符号。"""
    B, S = 24, 4
    im = Image.new("RGBA", (B * S, B * S), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    c = color

    def line(points, width=1):
        d.line([(x * S, y * S) for x, y in points], fill=c,
               width=width * S, joint="curve")

    def poly(points, outline=None, fill=None, width=1):
        pts = [(x * S, y * S) for x, y in points]
        d.polygon(pts, fill=fill)
        if outline:
            d.line(pts + [pts[0]], fill=outline, width=width * S, joint="curve")

    def rect(x0, y0, x1, y1, width=1, fill=None):
        d.rectangle((x0 * S, y0 * S, x1 * S, y1 * S),
                    outline=None if fill else c, fill=fill, width=width * S)

    def ellipse(x0, y0, x1, y1, width=1, fill=None):
        d.ellipse((x0 * S, y0 * S, x1 * S, y1 * S),
                  outline=None if fill else c, fill=fill, width=width * S)

    if key == "open":
        poly([(2, 7), (8, 7), (10, 9), (22, 9), (22, 20), (2, 20)], outline=c)
    elif key == "save":
        rect(3, 3, 21, 21)
        rect(7, 3, 17, 10)
        line([(6, 14), (18, 14)])
    elif key == "template":
        poly([(5, 2), (16, 2), (20, 6), (20, 22), (5, 22)], outline=c)
        line([(16, 2), (16, 6), (20, 6)])
        for y in (10, 14, 18):
            line([(8, y), (17, y)])
    elif key == "generate":
        rect(2, 8, 12, 21)
        line([(13, 14), (22, 14)], 2)
        poly([(18, 9), (23, 14), (18, 19)], fill=c)
    elif key in ("help", "about"):
        # 传统软件问号图标（几何绘制，不使用英文字母）
        d.arc((4 * S, 3 * S, 20 * S, 19 * S), start=180, end=350, fill=c, width=2 * S)
        d.arc((6 * S, 2 * S, 18 * S, 12 * S), start=180, end=0, fill=c, width=2 * S)
        line([(12, 11), (12, 15)], 2)
        d.ellipse((11 * S, 18 * S, 13 * S, 20 * S), fill=c)
    elif key == "basic":
        for y, x in ((7, 9), (13, 15), (19, 6)):
            line([(3, y), (21, y)])
            rect(x - 2, y - 3, x + 2, y + 3, 1, fill=c)
    elif key == "table":
        rect(2, 3, 22, 21)
        for x in (9, 16):
            line([(x, 3), (x, 21)])
        for y in (9, 15):
            line([(2, y), (22, y)])
    elif key == "sample":
        line([(8, 2), (16, 2)], 2)
        poly([(9, 2), (9, 14), (6, 20), (7, 22), (17, 22), (18, 20), (15, 14), (15, 2)],
             outline=c)
    elif key == "structure":
        for y in (5, 11, 17):
            poly([(3, y), (19, y - 2), (21, y + 2), (5, y + 4)], outline=c)
    elif key == "survey":
        ellipse(3, 2, 21, 20)
        poly([(12, 4), (15, 13), (12, 11), (9, 13)], fill=c)
    elif key == "water":
        poly([(12, 2), (6, 11), (6, 17), (18, 17), (18, 11)], outline=c)
        line([(6, 17), (18, 17)], 2)
        line([(8, 21), (16, 21)])
        line([(9, 13), (15, 13)])
    elif key == "sign":
        rect(3, 5, 21, 19)
        line([(6, 10), (18, 10)])
        line([(6, 14), (15, 14)])
    elif key in ("zoom_in", "zoom_out"):
        ellipse(3, 3, 17, 17, 2)
        line([(15, 15), (22, 22)], 2)
        line([(7, 10), (13, 10)])
        if key == "zoom_in":
            line([(10, 7), (10, 13)])
    elif key == "fit":
        for pts in ([(2, 8), (2, 2), (8, 2)], [(16, 2), (22, 2), (22, 8)],
                    [(2, 16), (2, 22), (8, 22)], [(16, 22), (22, 22), (22, 16)]):
            line(pts, 2)
    elif key == "refresh":
        d.arc((3 * S, 3 * S, 21 * S, 21 * S), start=35, end=330, fill=c, width=2 * S)
        poly([(18, 2), (23, 5), (18, 9)], fill=c)
    elif key == "home":
        rect(3, 4, 21, 20)
        line([(3, 9), (21, 9)])
        line([(9, 9), (9, 20)])
        line([(13, 13), (18, 13)])
        line([(13, 17), (18, 17)])
    elif key == "chart":
        line([(3, 21), (21, 21)])
        line([(3, 21), (3, 3)])
        for x0, x1, y in ((6, 9, 14), (10, 13, 8), (14, 17, 11), (18, 21, 5)):
            rect(x0, y, x1, 21, 1, fill=c)
    elif key == "exit":
        ellipse(6, 6, 18, 18)
        line([(12, 2), (12, 12)], 2)
    elif key == "edit":
        line([(4, 20), (4, 15), (17, 2), (21, 6), (8, 19), (4, 20)])
    else:
        ellipse(4, 4, 20, 20)
    return ImageTk.PhotoImage(im.resize((size, size), Image.LANCZOS))


class EditDialog(Toplevel):
    def __init__(self, master, title, fields, values):
        super().__init__(master)
        self.title(title)
        self.transient(master)
        _set_window_icon(self)
        self.resizable(False, False)
        self.result = None
        self.vars = {}
        self.configure(bg=WHITE)
        f = ttk.Frame(self, padding=12)
        f.pack(fill=BOTH, expand=True)
        for i, (key, label) in enumerate(fields):
            ttk.Label(f, text=label + "：", font=F_BODY).grid(
                row=i, column=0, sticky=E, pady=4, padx=(0, 8))
            v = StringVar(value=str(values.get(key, "")
                                    if values.get(key) is not None else ""))
            ttk.Entry(f, textvariable=v, width=34, font=F_BODY).grid(
                row=i, column=1, sticky=W, pady=4)
            self.vars[key] = v
        btn = ttk.Frame(f)
        btn.grid(row=len(fields), column=0, columnspan=2, pady=(12, 0))
        ttk.Button(btn, text="确定", command=self._ok, width=10).pack(side=LEFT, padx=6)
        ttk.Button(btn, text="取消", command=self.destroy, width=10).pack(side=LEFT, padx=6)
        self.bind("<Return>", lambda e: self._ok())
        _center_window(self, master)
        self.grab_set()
        self.focus_set()

    def _ok(self):
        self.result = {k: v.get() for k, v in self.vars.items()}
        self.destroy()


class NoticeDialog(Toplevel):
    """朴素工程软件风格的提示对话框：标题栏 + 信息区 + 按钮区。

    用于替代生硬的系统 messagebox（生成完成、数据检查、更新提示等），
    左上角带软件图标，支持自定义按钮与回调。
    """
    def __init__(self, master, title, lines, buttons=None, width=560):
        super().__init__(master)
        self.title(title)
        self.transient(master)
        _set_window_icon(self)
        self.resizable(False, False)
        self.configure(bg=WHITE)
        self.result = None

        head = Frame(self, bg=CAPTION, height=46)
        head.pack(fill=X)
        Label(head, text=title, font=F_HEAD, bg=CAPTION, fg=WHITE).pack(
            side=LEFT, padx=18, pady=10)

        body = Frame(self, bg=WHITE)
        body.pack(fill=BOTH, expand=True, padx=18, pady=14)
        for text in lines:
            if text is None:
                Frame(body, height=8, bg=WHITE).pack(fill=X)
                continue
            fnt, fg = (F_BODY, FG)
            if isinstance(text, tuple):
                text, fnt, fg = text
            Label(body, text=text, font=fnt, fg=fg, bg=WHITE,
                  justify=LEFT, anchor=W, wraplength=width - 46).pack(
                fill=X, anchor=W, pady=2)

        bar = Frame(self, bg=BG, height=48)
        bar.pack(fill=X)
        buttons = buttons or [("关闭", None)]
        for label, cmd in buttons:
            ttk.Button(bar, text=label, width=12,
                       command=(lambda c=cmd: (c() if c else None,
                                               self.destroy())[1])).pack(
                side=RIGHT, padx=(6, 12), pady=8)
        _center_window(self, master)
        self.grab_set()
        self.focus_set()


class AboutDialog(Toplevel):
    def __init__(self, master):
        super().__init__(master)
        self.title("关于 " + APP_NAME)
        self.transient(master)
        _set_window_icon(self)
        self.resizable(False, False)
        self.geometry("460x240")
        self.configure(bg=WHITE)
        head = Frame(self, bg=CAPTION, height=58)
        head.pack(fill=X)
        Label(head, text=APP_NAME, font=F_TITLE, bg=CAPTION, fg=WHITE).pack(
            side=LEFT, padx=(18, 8), pady=10)
        Label(head, text=APP_VER, font=F_SUB, bg=CAPTION, fg=MUTED).pack(side=LEFT)
        body = ttk.Frame(self, padding=16)
        body.pack(fill=BOTH, expand=True)
        ttk.Label(body, text="作者：杨了个羊", font=F_HEAD,
                  foreground=CAPTION).pack(anchor=W, pady=(12, 4))
        ttk.Label(body, text="微信：YZQ09061219", font=F_BODY,
                  foreground=FG).pack(anchor=W)
        ttk.Button(body, text="关闭", command=self.destroy, width=12).pack(pady=(14, 0))
        _center_window(self, master)
        self.grab_set()
        self.focus_set()


class App(Tk):
    def __init__(self):
        super().__init__()
        self._dpi_scale = _apply_dpi_scaling(self)
        self.bind("<Configure>", self._on_dpi_configure, add="+")
        self.title("%s %s" % (APP_NAME, APP_VER))
        self.geometry("1600x940")
        self.minsize(1200, 700)
        self.configure(bg=BG)
        _set_window_icon(self)
        self.data = None
        self.preview_img = None
        self._zoom = 1.0
        self._icons = {}
        self._nav_busy = False
        self.zoom_var = StringVar(value="100%")
        self.export_dir = self._load_export_dir()
        self._build_style()
        self._build_shell()
        self._bind_keys()
        self.status("就绪")
        # 每次启动自动检查版本（后台线程，不阻塞界面）；有新版则提示用户。
        UP.cleanup_pending()
        self.after(1200, self._startup_update_check)

    def _on_dpi_configure(self, event=None):
        """窗口尺寸/所在显示器变化时重新读取 DPI，做到高频感知。"""
        scale = _apply_dpi_scaling(self)
        if scale is not None:
            self._dpi_scale = scale

    # ------------------------------------------------------------------ 自动更新
    def _startup_update_check(self):
        def worker():
            state, info = UP.check_update()
            if state == "ok":
                self.after(0, lambda: self._prompt_update(info, startup=True))
            elif state == "error":
                self.after(0, lambda: self.status(
                    "版本检查未成功：%s（可点【帮助 → 软件更新】重试）" %
                    str(info.get("error") or "网络不可用")[:80]))
        threading.Thread(target=worker, daemon=True).start()

    def _prompt_update(self, info, startup=False):
        ver = info.get("version", "")
        notes = str(info.get("notes") or "").strip()
        lines = [
            ("发现新版本：%s（当前 %s）" % (ver, APP_VER), F_HEAD, CAPTION),
            None,
            ("发布日期：%s" % info.get("date", "") if info.get("date") else ""),
        ]
        if notes:
            lines += [None, (notes, F_BODY, FG)]
        lines += [None, ("确认后自动下载安装。", F_SMALL, MUTED)]
        NoticeDialog(self, "软件更新", lines, width=600, buttons=[
            ("立即更新", lambda: self._do_update(info)),
            ("稍后", None),
        ])

    def _do_update(self, info):
        url = info.get("url", "")
        dest = UP.pending_update_path()
        dlg = NoticeDialog(self, "正在下载更新", [
            ("正在下载新版本，请稍候……", F_HEAD, CAPTION),
            None,
            ("下载完成后将自动安装并重新启动软件。", F_BODY, FG),
        ], width=520, buttons=[("取消", None)])
        dlg.result = False

        def worker():
            try:
                def progress(r):
                    self.after(0, lambda r=r: self.status(
                        "正在下载更新：%d%%" % int(r * 100)))
                UP.download(url, dest, progress, info=info)
                self.after(0, lambda: self._finish_update(dest))
            except Exception as e:
                self.after(0, lambda e=e: NoticeDialog(self, "更新失败", [
                    ("下载更新包失败", F_HEAD, CAPTION),
                    None,
                    (str(e), F_BODY, FG),
                ], width=560, buttons=[("关闭", None)]))

        threading.Thread(target=worker, daemon=True).start()

    def _finish_update(self, dest):
        ok, msg = UP.install(dest)
        if ok:
            self.status(msg)
            self.destroy()
        else:
            messagebox.showinfo("更新", msg)

    # ------------------------------------------------------------------ 导出目录配置
    def _config_path(self):
        """配置文件放在程序目录（打包后即可执行文件同目录），便于记住导出路径。"""
        if getattr(sys, "frozen", False):
            base = os.path.dirname(sys.executable)
        else:
            base = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        return os.path.join(base, "软件配置.ini")

    def _load_export_dir(self):
        try:
            import configparser
            cp = configparser.ConfigParser()
            cp.read(self._config_path(), encoding="utf-8")
            p = cp.get("输出", "导出目录", fallback="")
            return p if p and os.path.isdir(p) else ""
        except Exception:
            return ""

    def _save_export_dir(self, path):
        try:
            import configparser
            cp = configparser.ConfigParser()
            cp.read(self._config_path(), encoding="utf-8")
            if not cp.has_section("输出"):
                cp.add_section("输出")
            cp.set("输出", "导出目录", path)
            with open(self._config_path(), "w", encoding="utf-8") as f:
                cp.write(f)
        except Exception:
            pass

    # ------------------------------------------------------------------ 图标
    def icon(self, key, size=16, color=SEL):
        k = (key, size, color)
        if k not in self._icons:
            self._icons[k] = _make_icon(key, size, color)
        return self._icons[k]

    # ------------------------------------------------------------------ 样式
    def _build_style(self):
        st = ttk.Style()
        try:
            st.theme_use("clam")
        except Exception:
            pass
        st.configure("TFrame", background=BG)
        st.configure("TLabel", background=BG, foreground=FG, font=F_BODY)
        st.configure("TButton", padding=(6, 4), font=F_BODY)
        st.configure("TEntry", font=F_BODY, padding=3)
        st.configure("Tool.TButton", padding=(5, 3), font=F_SMALL)

        st.configure("Work.TNotebook", background=BG, borderwidth=0)
        st.configure("Work.TNotebook.Tab", padding=(14, 8), font=F_BODY,
                     background="#d9dfe5", foreground=FG)
        st.map("Work.TNotebook.Tab",
               background=[("selected", WHITE)],
               foreground=[("selected", CAPTION)])

        st.configure("Treeview", rowheight=32, font=F_BODY,
                     background=WHITE, fieldbackground=WHITE, borderwidth=0)
        st.configure("Treeview.Heading", font=F_HEAD, background="#dfe4e9",
                     foreground=FG, padding=(6, 4))
        st.configure("Nav.Treeview", rowheight=34, font=F_BODY,
                     background=WHITE, fieldbackground=WHITE, borderwidth=0)
        st.configure("TLabelframe", background=GROUP, bordercolor=LINE)
        st.configure("TLabelframe.Label", background=GROUP,
                     font=F_HEAD, foreground=CAPTION)

    # ------------------------------------------------------------------ 工具栏
    def _tool_button(self, parent, key, text, cmd, sep=False):
        if sep:
            Frame(parent, bg="#b9c2cb", width=1).pack(side=LEFT, fill=Y, padx=6, pady=5)
        b = Frame(parent, bg=BAR, cursor="hand2", relief="flat", bd=0)
        b.pack(side=LEFT, padx=1, pady=4)
        Label(b, image=self.icon(key, 16, SEL), bg=BAR).pack(side=LEFT, padx=(6, 3), pady=3)
        lab = Label(b, text=text, font=F_SMALL, bg=BAR, fg=FG)
        lab.pack(side=RIGHT, padx=(0, 7), pady=3)
        for w in (b, lab):
            w.bind("<Button-1>", lambda e, c=cmd: c())
            w.bind("<Enter>", lambda e: b.configure(bg=HOVER) or
                   [c.configure(bg=HOVER) for c in b.winfo_children()])
            w.bind("<Leave>", lambda e: b.configure(bg=BAR) or
                   [c.configure(bg=BAR) for c in b.winfo_children()])
        return b

    def _build_menu(self):
        mb = Menu(self, font=F_BODY, bg=BAR)

        mf = Menu(mb, tearoff=0, font=F_BODY)
        mf.add_command(label="导入数据文件", command=self.import_excel)
        mf.add_command(label="提取标准数据表", command=self.download_template)
        mf.add_separator()
        mf.add_command(label="生成柱状图", command=self.export_mapgis)
        mf.add_separator()
        mf.add_command(label="退出", command=self.quit_app)
        mb.add_cascade(label="文件(F)", menu=mf)

        me = Menu(mb, tearoff=0, font=F_BODY)
        me.add_command(label="修改选中记录", command=self.edit_current)
        me.add_command(label="数据检查", command=self._run_data_check)
        me.add_command(label="刷新图面", command=self.refresh)
        mb.add_cascade(label="编辑(E)", menu=me)

        mv = Menu(mb, tearoff=0, font=F_BODY)
        mv.add_command(label="放大图面", command=lambda: self._zoom_by(1.25))
        mv.add_command(label="缩小图面", command=lambda: self._zoom_by(0.8))
        mv.add_command(label="全图显示", command=self.fit_preview)
        mb.add_cascade(label="视图(V)", menu=mv)

        md = Menu(mb, tearoff=0, font=F_BODY)
        for i, t in enumerate(TABS):
            md.add_command(label=t, command=lambda i=i: self.select_tab(i))
        mb.add_cascade(label="数据(D)", menu=md)

        mt = Menu(mb, tearoff=0, font=F_BODY)
        mt.add_command(label="提取标准数据表", command=self.download_template)
        mt.add_command(label="自定义表头", command=self.header_settings)
        mt.add_separator()
        mt.add_command(label="生成柱状图", command=self.export_mapgis)
        mt.add_separator()
        mt.add_command(label="水文柱状图", command=self.launch_hydro)
        mb.add_cascade(label="工具(T)", menu=mt)

        mh = Menu(mb, tearoff=0, font=F_BODY)
        mh.add_command(label="操作说明", command=self.help)
        mh.add_command(label="作者信息", command=self.author_info)
        mh.add_command(label="软件更新", command=self.software_update)
        mh.add_command(label="关于", command=self.about)
        mb.add_cascade(label="帮助(H)", menu=mh)
        self.configure(menu=mb)

    # ------------------------------------------------------------------ 工作区
    def _build_shell(self):
        """启动即进入钻孔柱状图工作区，不再显示功能导航主页。"""
        self._build_menu()
        self.work_frame = Frame(self, bg=BG)
        self.work_frame.pack(fill=BOTH, expand=True)
        self._build_ui(self.work_frame)
        self.work_frame.tkraise()

    def launch_hydro(self):
        """打开水文柱状图功能区：独立进程，共用同一软件图标。"""
        try:
            base = os.path.dirname(os.path.abspath(
                sys.executable if getattr(sys, "frozen", False) else __file__))
            if getattr(sys, "frozen", False):
                args = [sys.executable, "--run-module=hydro"]
            else:
                args = [sys.executable, os.path.join(base, "main.py"),
                        "--run-module=hydro"]
            subprocess.Popen(args, cwd=base)
            self.status("已打开水文柱状图功能区")
        except Exception as e:
            self.status("打开水文柱状图失败：" + str(e))

    # ------------------------------------------------------------------ 界面
    def _build_ui(self, parent):
        # 传统工程软件布局：菜单栏直接置顶，不使用装饰性彩色横幅。

        # 标准工具栏（成图系统常见的分段式工具条）
        bar = Frame(parent, bg=BAR, height=40, relief="groove", bd=1)
        bar.pack(side=TOP, fill=X)
        self._tool_button(bar, "open", "导入数据文件", self.import_excel)
        self._tool_button(bar, "template", "提取标准数据表", self.download_template, sep=True)
        self._tool_button(bar, "zoom_in", "放大图面", lambda: self._zoom_by(1.25), sep=True)
        self._tool_button(bar, "zoom_out", "缩小图面", lambda: self._zoom_by(0.8))
        self._tool_button(bar, "fit", "全图显示", self.fit_preview)
        self._tool_button(bar, "refresh", "刷新图面", self.refresh)
        self._tool_button(bar, "generate", "生成柱状图", self.export_mapgis, sep=True)
        self._tool_button(bar, "water", "水文柱状图", self.launch_hydro, sep=True)

        # 主体：左工程浏览器 / 中图面 / 右数据维护
        body = Frame(parent, bg=BG)
        body.pack(side=TOP, fill=BOTH, expand=True)
        self.paned = ttk.Panedwindow(body, orient=HORIZONTAL)
        self.paned.pack(fill=BOTH, expand=True, padx=4, pady=(4, 2))

        left = ttk.Frame(self.paned)
        center = ttk.Frame(self.paned)
        right = ttk.Frame(self.paned)
        self.paned.add(left, weight=0)
        self.paned.add(center, weight=2)
        self.paned.add(right, weight=1)
        self.after(120, self._init_sashes)

        # ---- 工程浏览器
        nav_head = Frame(left, bg=BAR, height=28)
        nav_head.pack(fill=X)
        Label(nav_head, text="工程浏览器", font=F_HEAD, bg=BAR,
              fg=CAPTION).pack(side=LEFT, padx=8)
        nav_wrap = ttk.Frame(left)
        nav_wrap.pack(fill=BOTH, expand=True, padx=3, pady=(3, 0))
        self.nav = ttk.Treeview(nav_wrap, show="tree", selectmode="browse",
                                style="Nav.Treeview")
        sb = ttk.Scrollbar(nav_wrap, orient=VERTICAL, command=self.nav.yview)
        self.nav.configure(yscrollcommand=sb.set)
        sb.pack(side=RIGHT, fill=Y)
        self.nav.pack(side=LEFT, fill=BOTH, expand=True)
        for i, tab in enumerate(TABS):
            self.nav.insert("", END, iid="tab%d" % i, text=tab,
                            image=self.icon(TAB_ICON[i], 16, MUTED))
        self.nav.selection_set("tab0")
        self.nav.bind("<<TreeviewSelect>>", self._on_nav)

        ov = ttk.Labelframe(left, text="钻孔基本信息", padding=8)
        ov.pack(fill=X, padx=5, pady=6)
        self.ov_vars = {}
        for i, (label, key) in enumerate([("钻孔编号", "hole"), ("矿段名称", "mine"),
                                          ("终孔深度", "end_depth"),
                                          ("比例尺", "scale")]):
            ttk.Label(ov, text=label + "：", font=F_SMALL, foreground=MUTED).grid(
                row=i, column=0, sticky=E, padx=(2, 6), pady=3)
            v = StringVar(value="—")
            ttk.Label(ov, textvariable=v, font=F_VAL, foreground=CAPTION).grid(
                row=i, column=1, sticky=W, pady=3)
            self.ov_vars[key] = v

        # ---- 图面显示（主工作区）
        self._build_preview(center)

        # ---- 数据维护（右侧停靠面板）
        dh = Frame(right, bg=BAR, height=28)
        dh.pack(fill=X)
        Label(dh, text="数据维护", font=F_HEAD, bg=BAR,
              fg=CAPTION).pack(side=LEFT, padx=8)
        self.nb = ttk.Notebook(right, style="Work.TNotebook")
        self.nb.pack(fill=BOTH, expand=True, padx=4, pady=(3, 4))
        self._tab_basic()
        self._tab_tables()
        self._tab_sample()
        self._tab_aux()
        self._tab_sign()
        self.nb.select(0)
        self.nb.bind("<<NotebookTabChanged>>", self._on_tab_changed)

        # ---- 状态栏
        status = Frame(parent, bg="#e0e4e8", height=28, relief="groove", bd=1)
        status.pack(side=BOTTOM, fill=X)
        self.var_status = StringVar(value="")
        Label(status, textvariable=self.var_status, font=F_SMALL, bg="#e0e4e8",
              fg=FG, anchor=W).pack(side=LEFT, padx=8, fill=X, expand=True)
        self.stat_vars = {}
        for label, key in (("钻孔编号", "hole"), ("终孔孔深", "depth"),
                           ("成图比例尺", "scale"), ("显示比例", "zoom")):
            Frame(status, bg="#b9c2cb", width=1).pack(side=LEFT, fill=Y, pady=3)
            Label(status, text=label + "：", font=F_SMALL, bg="#e0e4e8",
                  fg=MUTED).pack(side=LEFT, padx=(7, 2))
            v = StringVar(value="—")
            Label(status, textvariable=v, font=F_SMALL, bg="#e0e4e8",
                  fg=CAPTION).pack(side=LEFT, padx=(0, 7))
            self.stat_vars[key] = v
        self.progress = ttk.Progressbar(status, mode="determinate", length=70,
                                        maximum=100, value=0)
        self.progress.pack(side=RIGHT, padx=8)

    def _init_sashes(self):
        try:
            self.update_idletasks()
            w = self.paned.winfo_width()
            if w < 900:
                return
            left = 230
            center = max(500, w - left - 460)
            self.paned.sashpos(0, left)
            self.paned.sashpos(1, left + center)
        except Exception:
            pass

    # ------------------------------------------------------------------ 图面窗口
    def _build_preview(self, parent):
        head = Frame(parent, bg=WHITE, height=34)
        head.pack(fill=X)
        Label(head, image=self.icon("chart", 16, SEL), bg=WHITE).pack(
            side=LEFT, padx=(9, 4))
        Label(head, text="图面显示", font=F_HEAD, bg=WHITE, fg=CAPTION).pack(
            side=LEFT)
        self._tool_button(head, "fit", "全图显示", self.fit_preview)
        self._tool_button(head, "refresh", "刷新图面", self.refresh)
        Label(head, textvariable=self.zoom_var, font=F_SMALL, bg=WHITE,
              fg=MUTED).pack(side=RIGHT, padx=(0, 9))

        wrap = Frame(parent, bg=WHITE, relief="groove", bd=1)
        wrap.pack(fill=BOTH, expand=True)
        self.canvas = Canvas(wrap, bg="white", highlightthickness=0)
        self.hbar = Scrollbar(wrap, orient=HORIZONTAL, command=self.canvas.xview)
        self.vbar = Scrollbar(wrap, orient=VERTICAL, command=self.canvas.yview)
        self.canvas.configure(xscrollcommand=self.hbar.set,
                              yscrollcommand=self.vbar.set)
        self.vbar.pack(side=RIGHT, fill=Y)
        self.hbar.pack(side=BOTTOM, fill=X)
        self.canvas.pack(side=LEFT, fill=BOTH, expand=True)
        self.canvas.bind("<MouseWheel>", self._on_wheel)
        self._draw_empty_hint()

    def _draw_empty_hint(self):
        self.canvas.delete("empty")
        self.canvas.create_text(20, 20, anchor="nw", tags="empty",
                                text="未读入钻孔数据文件。\n"
                                     "请执行【文件 → 导入数据文件】读入数据，\n"
                                     "再执行【文件 → 生成柱状图】输出成果。",
                                fill=MUTED, font=F_BODY, justify="left")

    # ------------------------------------------------------------------ 导航同步
    def select_tab(self, idx):
        self.nb.select(idx)
        self._nav_busy = True
        self.nav.selection_set("tab%d" % idx)
        self._nav_busy = False

    def _on_nav(self, event=None):
        if self._nav_busy:
            return
        sel = self.nav.selection()
        if sel:
            try:
                self.nb.select(int(sel[0].replace("tab", "")))
            except Exception:
                pass

    def _on_tab_changed(self, event=None):
        if self._nav_busy:
            return
        idx = self.nb.index("current")
        if idx >= 0:
            self._nav_busy = True
            self.nav.selection_set("tab%d" % idx)
            self._nav_busy = False

    def _bind_keys(self):
        self.bind_all("<Control-o>", lambda e: self.import_excel())
        self.bind_all("<Control-g>", lambda e: self.export_mapgis())
        self.bind_all("<F1>", lambda e: self.help())
        self.bind_all("<F5>", lambda e: self.refresh())
        self.bind_all("<F6>", lambda e: self._run_data_check())

    # ------------------------------------------------------------------ 页签
    def _field(self, parent, row, col, label, key, width=20):
        ttk.Label(parent, text=label + "：", font=F_BODY).grid(
            row=row, column=col, sticky=E, padx=(8, 4), pady=4)
        v = StringVar()
        ttk.Entry(parent, textvariable=v, width=width).grid(
            row=row, column=col + 1, sticky=W, pady=4)
        if not hasattr(self, "header_vars"):
            self.header_vars = {}
        self.header_vars[key] = v

    def _tab_basic(self):
        f = ttk.Frame(self.nb, padding=10)
        self.nb.add(f, text=TABS[0])
        box = ttk.Labelframe(f, text="孔口座标与图面信息", padding=10)
        box.pack(fill=X)
        items = [
            ("矿段名称", "mine", 0, 0, 28), ("钻孔编号", "hole", 0, 2, 14),
            ("开孔日期", "open_date", 1, 0, 20), ("终孔日期", "end_date", 1, 2, 20),
            ("成图比例尺分母", "scale_den", 2, 0, 12),
            ("开孔方位角", "azimuth", 2, 2, 12),
            ("开孔倾角", "dip", 3, 0, 12), ("孔口座标 X", "x", 3, 2, 18),
            ("孔口座标 Y", "y", 4, 0, 18), ("孔口座标 H", "z", 4, 2, 12),
            ("图号", "fig_no", 5, 0, 12), ("顺序号", "order_no", 5, 2, 12),
        ]
        for label, key, r, c, w in items:
            self._field(box, r, c, label, key, w)
        ttk.Label(f, text="说明：填 100 / 200 / 500 等比例尺分母，即可按 1:N 成图。",
                  foreground=MUTED, font=F_SMALL).pack(anchor=W, pady=(8, 0))

    def _tree(self, parent, name, columns, heights=8, labels=None):
        wrap = ttk.Frame(parent)
        wrap.pack(fill=BOTH, expand=True, pady=(2, 6))
        tv = ttk.Treeview(wrap, columns=columns, show="headings", height=heights)
        tv.tag_configure("odd", background="#f4f6f8")
        labels = labels or {}
        for c in columns:
            text = labels.get(c, COL_CN.get(c, c))
            tv.heading(c, text=text)
            tv.column(c, width=max(72, min(190, len(text) * 12 + 34)), anchor=W)
        sb = ttk.Scrollbar(wrap, orient=VERTICAL, command=tv.yview)
        tv.configure(yscrollcommand=sb.set)
        sb.pack(side=RIGHT, fill=Y)
        tv.pack(side=LEFT, fill=BOTH, expand=True)
        tv.bind("<Double-1>", lambda e, n=name: self.edit_tree(n))
        self.trees[name] = (tv, columns)
        return tv

    def _tab_tables(self):
        self.trees = {}
        f = ttk.Frame(self.nb, padding=10)
        self.nb.add(f, text=TABS[1])
        g1 = ttk.Labelframe(f, text="回次进尺（双击记录可修改）", padding=6)
        g1.pack(fill=BOTH, expand=True)
        self._tree(g1, "runs", ["no", "start", "end", "advance", "core", "recovery"],
                   7, TREE_LABELS["runs"])
        g2 = ttk.Labelframe(f, text="分层与岩性描述", padding=6)
        g2.pack(fill=BOTH, expand=True)
        self._tree(g2, "layers", ["no", "boundary", "thickness", "recovery", "pattern", "desc"],
                   5, TREE_LABELS["layers"])

    def _tab_sample(self):
        f = ttk.Frame(self.nb, padding=10)
        self.nb.add(f, text=TABS[2])
        g1 = ttk.Labelframe(f, text="采样情况与分析结果", padding=6)
        g1.pack(fill=BOTH, expand=True)
        self._tree(g1, "samples", ["no", "start", "end", "length", "core",
                                   "recovery", "analysis_no", "single_value"],
                   8, TREE_LABELS["samples"])
        g2 = ttk.Labelframe(f, text="动水位变化曲线与标志面夹角", padding=6)
        g2.pack(fill=BOTH, expand=True)
        self._tree(g2, "extra", ["depth", "water_value", "angle", "remark"],
                   4, TREE_LABELS["extra"])

    def _tab_aux(self):
        f = ttk.Frame(self.nb, padding=10)
        self.nb.add(f, text=TABS[3])
        g1 = ttk.Labelframe(f, text="钻孔结构及封孔方法", padding=6)
        g1.pack(fill=BOTH, expand=True)
        self._tree(g1, "structure", ["start", "end", "diameter", "material", "length"],
                   4, TREE_LABELS["structure"])
        g2 = ttk.Labelframe(f, text="钻孔弯曲度测量结果表", padding=6)
        g2.pack(fill=BOTH, expand=True)
        self._tree(g2, "survey", ["depth", "azimuth", "dip"], 3, TREE_LABELS["survey"])
        g3 = ttk.Labelframe(f, text="孔深检查测量结果表", padding=6)
        g3.pack(fill=BOTH, expand=True)
        self._tree(g3, "depth_check", ["depth", "before", "after", "diff"],
                   3, TREE_LABELS["depth_check"])

    def _tab_sign(self):
        f = ttk.Frame(self.nb, padding=12)
        self.nb.add(f, text=TABS[4])
        box = ttk.Labelframe(f, text="图签", padding=12)
        box.pack(fill=BOTH, expand=True)
        self.sign_vars = {}
        keys = [("拟编", "author"), ("审核", "checker"), ("微机制图", "drawer"),
                ("总工程师", "engineer"), ("法定代表人", "legal"),
                ("日期", "date"), ("资料来源", "source"), ("单位", "company")]
        for i, (label, key) in enumerate(keys):
            ttk.Label(box, text=label + "：", font=F_BODY).grid(
                row=i, column=0, sticky=E, padx=(6, 8), pady=5)
            v = StringVar()
            ttk.Entry(box, textvariable=v, width=32).grid(row=i, column=1, sticky=W, pady=5)
            self.sign_vars[key] = (label, v)

    # ------------------------------------------------------------------ 数据
    def load_ui(self):
        d = self.data
        if not d:
            return
        for key, v in getattr(self, "header_vars", {}).items():
            v.set("" if d["header"].get(key) is None else str(d["header"][key]))
        for key, (label, v) in self.sign_vars.items():
            val = d.get("sign", {}).get(label, "")
            if label == "微机制图":
                val = val or d.get("sign", {}).get("制图", "")
            v.set(val)
        for name, (tv, cols) in self.trees.items():
            tv.delete(*tv.get_children())
            for i, row in enumerate(self._rows_for(name)):
                tv.insert("", END, values=[row.get(c, "") for c in cols],
                          tags=("odd",) if i % 2 else ())

    def _rows_for(self, name):
        if name == "runs":
            return self.data["runs"]
        if name == "layers":
            return self.data["layers"]
        if name == "samples":
            return self.data["samples"]
        if name == "structure":
            return self.data["structure"]
        if name == "survey":
            return self.data["survey"]
        if name == "depth_check":
            return self.data["depth_check"]
        if name == "extra":
            waters = self.data.get("water", [])
            flags = self.data.get("flags", [])
            n = max(len(waters), len(flags))
            out = []
            for i in range(n):
                w = waters[i] if i < len(waters) else {}
                fl = flags[i] if i < len(flags) else {}
                out.append({"depth": w.get("depth", fl.get("depth", "")),
                            "water_value": w.get("value", ""),
                            "angle": fl.get("angle", ""),
                            "remark": fl.get("remark", "")})
            return out
        return []

    def collect_ui(self):
        d = self.data
        if not d:
            return
        for key, v in self.header_vars.items():
            raw = v.get().strip()
            if key in ("x", "y", "z", "scale_den"):
                try:
                    val = float(raw) if raw else None
                except ValueError:
                    val = None
                d["header"][key] = val
            else:
                d["header"][key] = raw
        if d["header"].get("scale_den"):
            d["header"]["scale"] = "1:%d" % int(d["header"]["scale_den"])
        for key, (label, v) in self.sign_vars.items():
            if v.get().strip():
                d["sign"][label] = v.get().strip()
        self.update_overview()

    def edit_current(self):
        tab = self.nb.index("current")
        order = ["runs", "layers", "samples", "structure", "depth_check"]
        name = order[tab] if 0 <= tab < len(order) else "runs"
        if name in getattr(self, "trees", {}):
            self.edit_tree(name)
        else:
            messagebox.showinfo("提示", "当前页面没有可修改的数据记录")

    def edit_tree(self, name):
        tv, cols = self.trees[name]
        sel = tv.selection()
        if not sel:
            messagebox.showinfo("提示", "请先选中一条记录，再执行修改")
            return
        rows = self._rows_for(name)
        idx = tv.index(sel[0])
        if idx >= len(rows):
            return
        labels = TREE_LABELS.get(name, {})
        fields = [(c, labels.get(c, COL_CN.get(c, c))) for c in cols]
        dlg = EditDialog(self, "修改第 %d 条记录" % (idx + 1), fields, rows[idx])
        self.wait_window(dlg)
        if dlg.result is None:
            return
        numeric = {"no", "start", "end", "advance", "core", "recovery", "boundary",
                   "thickness", "length", "diameter", "material", "depth", "before",
                   "after", "water_value", "angle"}
        for k, val in dlg.result.items():
            if k in numeric and val.strip():
                try:
                    rows[idx][k] = float(val)
                except ValueError:
                    rows[idx][k] = val.strip()
            else:
                rows[idx][k] = val.strip()
        if name == "extra":
            self._sync_extra(rows)
        self.refresh()

    def _sync_extra(self, rows):
        waters, flags = [], []
        for r in rows:
            if r.get("depth") not in ("", None) and r.get("water_value") not in ("", None):
                try:
                    waters.append({"depth": float(r["depth"]), "value": float(r["water_value"])})
                except (TypeError, ValueError):
                    pass
            if r.get("angle") not in ("", None) or r.get("remark"):
                flags.append({"depth": r.get("depth", 0), "angle": r.get("angle"),
                              "remark": r.get("remark", "")})
        self.data["water"] = waters
        self.data["flags"] = flags

    # ------------------------------------------------------------------ 动作
    def import_excel(self):
        path = filedialog.askopenfilename(
            title="导入钻孔数据文件（.xls / .xlsx）",
            filetypes=[("Excel 工作表", "*.xls *.xlsx *.xlsm"), ("所有文件", "*.*")])
        if not path:
            return
        self.status("正在读入 %s ..." % os.path.basename(path))
        self.progress.configure(value=20)
        try:
            self.data = excel_io.parse(path)
            self.load_ui()
            self.update_overview()
            self.progress.configure(value=100)
            self.refresh()
            self.status("已读入：%s ｜ 钻孔编号 %s ｜ 回次 %d ｜ 分层 %d" % (
                os.path.basename(path), self.data["header"].get("hole", ""),
                len(self.data["runs"]), len(self.data["layers"])))
            self._run_data_check(auto=True)
        except Exception as e:
            self.progress.configure(value=0)
            messagebox.showerror("导入失败", "%s\n\n%s" % (e, traceback.format_exc(limit=2)))
            self.status("导入失败：" + str(e))

    def _run_data_check(self, auto=False):
        """读取完成后自动检查数据一致性，并把结果提示给用户。"""
        if not self.data:
            if not auto:
                messagebox.showinfo("数据检查", "请先导入数据文件")
            return
        issues = excel_io.check_data(self.data)
        errors = [x for x in issues if x[0] == "错误"]
        hints = [x for x in issues if x[0] == "提示"]
        self.status("数据检查完成：错误 %d 项，提示 %d 项" % (len(errors), len(hints)))
        lines = [
            ("检查结论：发现 %d 项错误、%d 项提示" % (len(errors), len(hints)),
             F_HEAD, CAPTION),
        ]
        if not issues:
            lines += [None, ("数据检查通过，未发现问题，可以生成柱状图。", F_BODY, FG)]
        else:
            if errors:
                lines.append(None)
                for _, item, msg in errors[:12]:
                    lines.append(("〔错误〕%s：%s" % (item, msg), F_BODY, "#a1261b"))
                if len(errors) > 12:
                    lines.append(("……另有 %d 项错误" % (len(errors) - 12), F_SMALL, MUTED))
            if hints:
                lines.append(None)
                for _, item, msg in hints[:12]:
                    lines.append(("〔提示〕%s：%s" % (item, msg), F_BODY, "#8a6d00"))
                if len(hints) > 12:
                    lines.append(("……另有 %d 项提示" % (len(hints) - 12), F_SMALL, MUTED))
            lines += [None, ("可在右侧“数据维护”页双击记录修改后，重新检查或生成。",
                             F_SMALL, MUTED)]
        NoticeDialog(self, "数据检查", lines, width=640)

    def export_mapgis(self):
        """生成柱状图：输出 MapGIS 点 / 线 / 区文件及工程文件。"""
        if not self.data:
            messagebox.showinfo("提示", "请先导入数据文件")
            return
        self.collect_ui()
        d = filedialog.askdirectory(
            title="选择柱状图成果输出目录",
            initialdir=self.export_dir if self.export_dir and os.path.isdir(self.export_dir) else None)
        if not d:
            return
        self.export_dir = d
        self._save_export_dir(d)
        self.status("正在生成柱状图（MapGIS 点 / 线 / 区文件及工程文件）...")
        self.progress.configure(value=30)
        try:
            res = CH.export(self.data, d, base_name=self.data["header"].get("hole") or "ZK")
            self.progress.configure(value=100)
            s = res["stats"]
            msg = ("柱状图已生成：\n%s\n\n点图元 %d 个\n线图元 %d 个\n区图元 %d 个\n\n"
                   "工程文件：%s" % (d, s["notes"], s["lines"], s["regions"],
                                    os.path.basename(res["mpj"])))
            self.status("柱状图生成完成：%s（点%d / 线%d / 区%d）" % (
                d, s["notes"], s["lines"], s["regions"]))
            NoticeDialog(self, "生成完成", [
                ("柱状图已生成", F_HEAD, CAPTION),
                None,
                ("输出目录：%s" % d, F_BODY, FG),
                ("点图元 %d 个　线图元 %d 个　区图元 %d 个" % (
                    s["notes"], s["lines"], s["regions"]), F_BODY, FG),
                None,
                ("工程文件：%s" % os.path.basename(res["mpj"]), F_SMALL, MUTED),
            ], width=560, buttons=[
                ("打开输出目录", lambda: self._open_dir(d)),
                ("关闭", None),
            ])
        except Exception as e:
            self.progress.configure(value=0)
            messagebox.showerror("生成失败", "%s\n\n%s" % (e, traceback.format_exc(limit=2)))
            self.status("生成失败：" + str(e))

    def _open_dir(self, path):
        try:
            os.startfile(path)
        except Exception:
            pass

    def download_template(self):
        src = _res(os.path.join("template", "钻孔柱状图数据模板.xlsx"))
        if not os.path.exists(src):
            messagebox.showerror("错误", "标准数据表缺失：%s" % src)
            return
        path = filedialog.asksaveasfilename(
            title="导出标准数据表", defaultextension=".xlsx",
            filetypes=[("Excel 工作簿", "*.xlsx")],
            initialfile="钻孔柱状图标准数据表.xlsx")
        if not path:
            return
        try:
            with open(src, "rb") as f, open(path, "wb") as g:
                g.write(f.read())
            messagebox.showinfo("完成", "标准数据表已导出：\n%s" % path)
        except Exception as e:
            messagebox.showerror("导出失败", str(e))

    def header_settings(self):
        """自定义表头：为字段添加可识别列名，改了数据表列名后仍能识别。"""
        dlg = Toplevel(self)
        dlg.title("自定义表头")
        dlg.transient(self)
        _set_window_icon(dlg)
        dlg.configure(bg=BG)
        dlg.geometry("780x600")
        dlg.minsize(640, 420)

        head = Frame(dlg, bg=CAPTION, height=46)
        head.pack(fill=X)
        Label(head, text="自定义表头", font=F_HEAD, bg=CAPTION,
              fg=WHITE).pack(side=LEFT, padx=16, pady=10)

        tip = Label(dlg, bg=BG, fg=MUTED, font=F_SMALL, anchor=W,
                    justify=LEFT,
                    text="在数据表里改了列名后，把新列名填到对应字段（多个用顿号分隔），"
                         "导入时即可按新名称识别；留空则使用默认名称。")
        tip.pack(fill=X, padx=16, pady=(10, 6))

        wrap = Frame(dlg, bg=BG)
        wrap.pack(fill=BOTH, expand=True, padx=12)
        canvas = Canvas(wrap, bg=BG, highlightthickness=0)
        sb = Scrollbar(wrap, orient=VERTICAL, command=canvas.yview)
        canvas.configure(yscrollcommand=sb.set)
        sb.pack(side=RIGHT, fill=Y)
        canvas.pack(side=LEFT, fill=BOTH, expand=True)
        inner = Frame(canvas, bg=BG)
        canvas.create_window((0, 0), window=inner, anchor="nw")

        custom = HD.load()
        entries = {}
        for group in HD.GROUPS:
            Label(inner, text=group, font=F_HEAD, bg=BAR, fg=CAPTION,
                  anchor=W).pack(fill=X, padx=(8, 4), pady=(10, 4))
            for key, name, defaults, g in HD.FIELDS:
                if g != group:
                    continue
                row = Frame(inner, bg=BG)
                row.pack(fill=X, padx=(12, 4), pady=2)
                Label(row, text=name, font=F_BODY, bg=BG, fg=FG,
                      width=18, anchor=W).pack(side=LEFT)
                Label(row, text="默认：" + "、".join(defaults), font=F_SMALL,
                      bg=BG, fg=MUTED, width=32, anchor=W).pack(side=LEFT)
                var = StringVar(value="、".join(custom.get(key, [])))
                Entry(row, textvariable=var, font=F_BODY, width=26).pack(
                    side=LEFT, padx=(6, 0))
                entries[key] = var

        def on_config(e=None):
            canvas.configure(scrollregion=canvas.bbox("all"))
        inner.bind("<Configure>", on_config)
        dlg.after(80, on_config)

        def do_save():
            try:
                HD.save({k: v.get() for k, v in entries.items()})
                messagebox.showinfo("完成", "表头设置已保存。\n"
                                    "重新导入数据表后按新列名识别。", parent=dlg)
                dlg.destroy()
            except Exception as e:
                messagebox.showerror("保存失败", str(e), parent=dlg)

        def do_clear():
            for k, v in entries.items():
                v.set("")

        bar = Frame(dlg, bg=BG, height=48)
        bar.pack(fill=X)
        ttk.Button(bar, text="保存", command=do_save, width=10).pack(
            side=RIGHT, padx=(6, 12), pady=8)
        ttk.Button(bar, text="清空全部", command=do_clear, width=10).pack(
            side=RIGHT, padx=(6, 0), pady=8)
        ttk.Button(bar, text="关闭", command=dlg.destroy, width=10).pack(
            side=RIGHT, padx=(6, 0), pady=8)
        _center_window(dlg, self)
        dlg.grab_set()
        dlg.focus_set()

    def help(self):
        NoticeDialog(self, "操作说明", [
            ("钻孔柱状图", F_HEAD, CAPTION),
            ("1. 导入本系统内置标准数据表，自动完成数据检查。", F_BODY, FG),
            ("2. 如改动了数据表列名，用【工具 → 自定义表头】把新列名填入对应字段。", F_BODY, FG),
            ("3. 维护回次、分层、样品与图签数据，预览图面。", F_BODY, FG),
            ("4. 生成 MapGIS 点、线、区文件及工程文件。", F_BODY, FG),
            None,
            ("水文柱状图", F_HEAD, CAPTION),
            ("1. 通过【工具 → 水文柱状图】打开独立窗口，导入 Excel 数据。", F_BODY, FG),
            ("2. 维护分层、RQD、力学样并预览图面。", F_BODY, FG),
            ("3. 导出 DXF、MAPGIS、PDF、PNG 成果文件。", F_BODY, FG),
        ], width=560, buttons=[("关闭", None)])

    def author_info(self):
        NoticeDialog(self, "作者信息", [
            ("钻孔柱状图计算机辅助成图系统", F_HEAD, CAPTION),
            ("版本：" + APP_VER, F_BODY, FG),
            None,
            ("作者：杨了个羊", F_HEAD, CAPTION),
            ("微信：YZQ09061219", F_BODY, FG),
        ], width=460, buttons=[("关闭", None)])

    def software_update(self):
        """软件更新：在线检查版本，发现新版自动下载并安装。"""
        dlg = Toplevel(self)
        dlg.title("软件更新")
        dlg.transient(self)
        _set_window_icon(dlg)
        dlg.resizable(False, False)
        dlg.configure(bg=WHITE)
        head = Frame(dlg, bg=CAPTION, height=46)
        head.pack(fill=X)
        Label(head, text="软件更新", font=F_HEAD, bg=CAPTION,
              fg=WHITE).pack(side=LEFT, padx=16, pady=10)
        body = ttk.Frame(dlg, padding=16)
        body.pack(fill=BOTH, expand=True)
        ttk.Label(body, text="当前版本：%s" % APP_VER, font=F_HEAD,
                  foreground=CAPTION).pack(anchor=W)
        status = ttk.Label(body, text="正在检查……", font=F_BODY,
                           foreground=FG, wraplength=430, justify=LEFT)
        status.pack(anchor=W, pady=(10, 6))
        btn = ttk.Frame(body)
        btn.pack(anchor=W, pady=(6, 0))
        b_check = ttk.Button(btn, text="重新检查", width=12)
        b_check.pack(side=LEFT, padx=(0, 8))
        ttk.Button(btn, text="关闭", command=dlg.destroy, width=12).pack(side=LEFT)
        _center_window(dlg, self)
        dlg.grab_set()
        dlg.focus_set()

        def worker(show_none=True):
            state, info = UP.check_update()
            if state == "ok":
                dlg.after(0, lambda: (status.configure(
                    text="发现新版本：%s\n%s" % (
                        info.get("version", ""),
                        str(info.get("notes") or "").strip())),
                    b_check.configure(text="立即更新",
                                      command=lambda: (dlg.destroy(),
                                                       self._do_update(info)))))
            elif state == "none":
                dlg.after(0, lambda: status.configure(
                    text="当前已是最新版本（%s）。" % info.get("version", APP_VER)))
            else:
                dlg.after(0, lambda: status.configure(
                    text="检查失败：%s" % info.get("error", "网络不可用")))
        b_check.configure(command=lambda: (status.configure(text="正在检查在线版本……"),
                                           threading.Thread(target=worker,
                                                            daemon=True).start()))
        threading.Thread(target=worker, daemon=True).start()

    def about(self):
        AboutDialog(self)

    def quit_app(self):
        if messagebox.askokcancel("退出", "确定退出钻孔柱状图计算机辅助成图系统吗？"):
            self.destroy()

    # ------------------------------------------------------------------ 图面刷新
    def update_overview(self):
        if not getattr(self, "ov_vars", None) or not self.data:
            return
        h = self.data.get("header", {})
        end = h.get("fig_to")
        if end is None and self.data.get("runs"):
            end = max((r.get("end") or 0) for r in self.data["runs"])
        vals = {
            "hole": h.get("hole") or "—", "mine": h.get("mine") or "—",
            "end_depth": ("%s m" % end) if end else "—",
            "scale": h.get("scale") or "—",
        }
        for k, v in vals.items():
            if k in self.ov_vars:
                self.ov_vars[k].set(str(v))
        if getattr(self, "stat_vars", None):
            self.stat_vars["hole"].set(str(h.get("hole") or "—"))
            self.stat_vars["depth"].set(("%s m" % end) if end else "—")
            self.stat_vars["scale"].set(str(h.get("scale") or "—"))

    def status(self, msg):
        self.var_status.set(msg)
        self.update_idletasks()

    def refresh(self):
        if not self.data:
            self._draw_empty_hint()
            return
        self.collect_ui()
        self.zoom_var.set("%d%%" % int(self._zoom * 100))
        if getattr(self, "stat_vars", None):
            self.stat_vars["zoom"].set("%d%%" % int(self._zoom * 100))
        try:
            img = RN.render(self.data, scale=max(1.2, self._zoom * 2.6))
            self.preview_img = ImageTk.PhotoImage(img)
            self.canvas.delete("all")
            self.canvas.create_image(0, 0, anchor="nw", image=self.preview_img)
            self.canvas.configure(scrollregion=(0, 0, img.width, img.height))
        except Exception as e:
            self.status("图面刷新失败：" + str(e))

    def _zoom_by(self, k):
        self._zoom = max(0.35, min(4.0, self._zoom * k))
        self.refresh()

    def fit_preview(self):
        self._zoom = 1.0
        self.refresh()

    def _on_wheel(self, event):
        self.canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        return "break"


def main():
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
