# -*- coding: utf-8 -*-
"""软件自动更新：启动时检查版本、提示用户、下载并自动安装。

更新源为 GitHub 仓库中的版本清单 version.json（raw 直链，无需 Release、
无需用户登录）。用户只需在提示框中确认，程序自行下载新版本可执行文件并
替换安装，不需要手动到 GitHub 下载。
"""
from __future__ import annotations

import json
import os
import re
import subprocess
import sys
import urllib.request

CURRENT_VERSION = "v2.2"
REPO_URL = "https://github.com/yzq0906/Computer-Aided-Borehole-Log-System"
RAW_BASE = ("https://raw.githubusercontent.com/yzq0906/"
            "Computer-Aided-Borehole-Log-System/master")
VERSION_URL = RAW_BASE + "/version.json"
TIMEOUT = 12


def version_key(text):
    """'v2.2' -> (2, 2)，用于大小比较。"""
    nums = re.findall(r"\d+", str(text or ""))
    return tuple(int(n) for n in nums) or (0,)


def app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def check_update(url=VERSION_URL):
    """返回 (状态, 信息字典)。状态：'ok' / 'none' / 'error'。"""
    try:
        # 加时间戳避免 raw CDN 缓存旧清单（尤其版本刚发布时）。
        sep = "&" if "?" in url else "?"
        fetch_url = "%s%st=%d" % (url, sep, int(__import__("time").time()))
        req = urllib.request.Request(fetch_url,
                                     headers={"User-Agent": "BoreholeLog/2.2"})
        with urllib.request.urlopen(req, timeout=TIMEOUT) as resp:
            data = json.loads(resp.read().decode("utf-8", "ignore"))
    except Exception as e:
        return "error", {"error": str(e)}
    remote = str(data.get("version") or "").strip()
    if not remote:
        return "error", {"error": "版本清单缺少版本号"}
    info = {
        "version": remote,
        "date": data.get("date", ""),
        "notes": data.get("notes", ""),
        "url": data.get("url") or (RAW_BASE + "/releases/BoreholeLogSystem.exe"),
        "size_mb": data.get("size_mb"),
    }
    newer = version_key(remote) > version_key(CURRENT_VERSION)
    return ("ok", info) if newer else ("none", info)


def _target_exe():
    """当前程序的可执行文件路径；开发模式下为 None（不替换 python.exe）。"""
    if not getattr(sys, "frozen", False):
        return None
    return os.path.abspath(sys.executable)


def download(url, dest, progress=None):
    """下载更新包到 dest，返回 dest。progress(ratio) 可选回调。"""
    req = urllib.request.Request(url, headers={"User-Agent": "BoreholeLog/2.2"})
    with urllib.request.urlopen(req, timeout=60) as resp:
        total = int(resp.headers.get("Content-Length") or 0)
        done = 0
        with open(dest, "wb") as f:
            while True:
                chunk = resp.read(1024 * 256)
                if not chunk:
                    break
                f.write(chunk)
                done += len(chunk)
                if progress and total:
                    progress(done / float(total))
    if os.path.getsize(dest) < 1024 * 100:
        raise RuntimeError("下载文件异常（过小），已取消更新")
    return dest


def install(downloaded_exe):
    """用下载包替换当前 exe 并重启；开发模式仅返回提示。"""
    exe = _target_exe()
    if not exe:
        return False, "开发调试模式下不替换可执行文件，更新包已下载。"
    base, ext = os.path.splitext(exe)
    old = base + ".old" + ext
    try:
        if os.path.exists(old):
            os.remove(old)
        # Windows 允许重命名正在运行的 exe；再放入新 exe，最后重启。
        os.replace(exe, old)
        os.replace(downloaded_exe, exe)
        subprocess.Popen([exe], close_fds=True)
        return True, "更新已安装，正在重新启动。"
    except Exception as e:
        # 回滚：若新文件已就位但重命名失败，尽量还原旧 exe
        try:
            if os.path.exists(old) and not os.path.exists(exe):
                os.replace(old, exe)
        except Exception:
            pass
        return False, "安装失败：%s" % e


def pending_update_path():
    return os.path.join(app_dir(), "update_new.exe")


def cleanup_pending():
    """启动时清理上次遗留的临时更新包。"""
    p = pending_update_path()
    try:
        if os.path.exists(p):
            os.remove(p)
    except Exception:
        pass
