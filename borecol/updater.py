# -*- coding: utf-8 -*-
"""软件自动更新：启动时检查版本、提示用户、下载并自动安装。

为应对 raw.githubusercontent.com 在国内网络下不可达的情况，版本清单与
安装包均支持多个源依次回退（GitHub raw、GitHub API、gh-proxy、jsDelivr、Gcore jsDelivr）。
超过 20MB 的安装包以分卷形式发布，下载后合并并用 SHA-256 校验。
"""
from __future__ import annotations

import ctypes
import base64
import hashlib
import json
import os
import re
import subprocess
import sys
import time
import urllib.request

CURRENT_VERSION = "v2.8"
REPO_URL = "https://github.com/yzq0906/Computer-Aided-Borehole-Log-System"
RAW_BASE = ("https://raw.githubusercontent.com/yzq0906/"
            "Computer-Aided-Borehole-Log-System/master")
GH_API_BASE = ("https://gh-proxy.com/https://api.github.com/repos/"
               "yzq0906/Computer-Aided-Borehole-Log-System/contents")
GH_PROXY_BASE = ("https://gh-proxy.com/https://raw.githubusercontent.com/"
                 "yzq0906/Computer-Aided-Borehole-Log-System/master")
CDN_BASE = ("https://cdn.jsdelivr.net/gh/"
            "yzq0906/Computer-Aided-Borehole-Log-System@master")
GCORE_BASE = ("https://gcore.jsdelivr.net/gh/"
              "yzq0906/Computer-Aided-Borehole-Log-System@master")
VERSION_SOURCES = [RAW_BASE, GH_API_BASE, GH_PROXY_BASE, CDN_BASE, GCORE_BASE]
VERSION_PATH = "/version.json"
VERSION_URL = RAW_BASE + VERSION_PATH       # 兼容旧调用
TIMEOUT = 8
UA = {"User-Agent": "BoreholeLog/2.8"}


def version_key(text):
    """'v2.3' -> (2, 3)，用于大小比较。"""
    nums = re.findall(r"\d+", str(text or ""))
    return tuple(int(n) for n in nums) or (0,)


def app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _fetch(url, timeout=TIMEOUT):
    """读取 URL 内容，返回 bytes。"""
    req = urllib.request.Request(url, headers=UA)
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read()


def _fetch_json(base):
    sep = "&" if "?" in base else "?"
    if "api.github.com" in base:
        # GitHub 内容 API 返回 base64，且不受 raw/CDN 缓存影响。
        url = "%s%s?ref=master&t=%d" % (base, VERSION_PATH, int(time.time()))
        raw = json.loads(_fetch(url).decode("utf-8", "ignore"))
        text = base64.b64decode(raw.get("content") or "").decode(
            "utf-8", "ignore")
    else:
        url = "%s%s%st=%d" % (base, VERSION_PATH, sep, int(time.time()))
        text = _fetch(url).decode("utf-8", "ignore")
    data = json.loads(text)
    if not data.get("version"):
        raise ValueError("版本清单缺少版本号")
    return data, base


def check_update(url=None):
    """返回 (状态, 信息字典)。状态：'ok' / 'none' / 'error'。

    依次尝试多个源；任一源成功即返回。info['source'] 记录可用源，
    供下载时优先使用同一条线路。
    """
    bases = [url] if url else VERSION_SOURCES
    errors = []
    data = None
    used = None
    for base in bases:
        try:
            data, used = _fetch_json(base.rstrip("/"))
            break
        except Exception as e:
            errors.append("%s: %s" % (base.split("/")[2], e))
    if data is None:
        return "error", {"error": "；".join(errors) or "网络不可用"}

    remote = str(data.get("version") or "").strip()
    info = {
        "version": remote,
        "date": data.get("date", ""),
        "notes": data.get("notes", ""),
        "url": data.get("url") or (RAW_BASE + "/releases/BoreholeLogSystem.exe"),
        "parts": data.get("parts") or [],
        "part_sizes": data.get("part_sizes") or [],
        "sha256": str(data.get("sha256") or ""),
        "size_mb": data.get("size_mb"),
        "source": used,
    }
    newer = version_key(remote) > version_key(CURRENT_VERSION)
    return ("ok", info) if newer else ("none", info)


def _candidate_urls(url, source):
    """把清单里的 raw 地址映射到其他 CDN 源。"""
    out = [url]
    path = ""
    if "/master/" in url:
        path = url.split("/master/", 1)[1]
    elif "@master/" in url:
        path = url.split("@master/", 1)[1]
    if path:
        for base in VERSION_SOURCES:
            cand = base + "/" + path
            if cand not in out:
                out.append(cand)
    # 优先使用版本检查成功的线路（API 源只用于清单，下载走代理 raw）
    if source:
        dl_source = GH_PROXY_BASE if "api.github.com" in source else source
        pref = dl_source.rstrip("/") + "/" + path if path else ""
        if pref and pref in out:
            out.remove(pref)
            out.insert(0, pref)
    return out


def _download_to(url, path, progress=None, timeout=60):
    req = urllib.request.Request(url, headers=UA)
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        total = int(resp.headers.get("Content-Length") or 0)
        done = 0
        with open(path, "wb") as f:
            while True:
                chunk = resp.read(1024 * 256)
                if not chunk:
                    break
                f.write(chunk)
                done += len(chunk)
                if progress and total:
                    progress(done / float(total))
    if os.path.getsize(path) < 1024:
        raise RuntimeError("下载文件异常（过小）：%s" % url)


def _download_one(url, dest, source, progress=None):
    """单文件下载，多源回退。"""
    errors = []
    for cand in _candidate_urls(url, source):
        try:
            _download_to(cand, dest, progress=progress)
            return
        except Exception as e:
            errors.append("%s: %s" % (cand.split("/")[2], e))
            if os.path.exists(dest):
                try:
                    os.remove(dest)
                except Exception:
                    pass
    raise RuntimeError("所有下载源均失败：%s" % "；".join(errors))


def _download_parts(parts, dest, source, progress=None):
    """分卷下载、合并、校验。"""
    tmp_files = []
    errors = []
    try:
        # API 源只提供清单；分卷实际下载走 raw 线路。
        dl_source = GH_PROXY_BASE if source and "api.github.com" in source else (
            source or RAW_BASE)
        for i, part in enumerate(parts):
            url = part if str(part).startswith("http") else (
                dl_source.rstrip("/") + "/" + str(part))
            tmp = dest + ".part%d" % (i + 1)
            tmp_files.append(tmp)
            try:
                def sub(p, i=i):
                    if progress:
                        progress((i + p) / float(len(parts)))
                _download_one(url, tmp, source, progress=sub)
            except Exception as e:
                errors.append(str(e))
                raise
        sha = hashlib.sha256()
        with open(dest, "wb") as out:
            for tmp in tmp_files:
                with open(tmp, "rb") as f:
                    while True:
                        chunk = f.read(1024 * 1024)
                        if not chunk:
                            break
                        out.write(chunk)
                        sha.update(chunk)
        if progress:
            progress(1.0)
        return sha.hexdigest()
    finally:
        for tmp in tmp_files:
            try:
                if os.path.exists(tmp):
                    os.remove(tmp)
            except Exception:
                pass


def download(url, dest, progress=None, info=None):
    """下载更新包到 dest，返回 dest。progress(ratio) 可选回调。"""
    info = info or {}
    source = info.get("source")
    parts = info.get("parts") or []
    if parts:
        actual = _download_parts(parts, dest, source, progress)
        expected = str(info.get("sha256") or "").strip().lower()
        if expected and actual != expected:
            os.remove(dest)
            raise RuntimeError("安装包校验失败，已取消更新（请重新下载）")
    else:
        _download_one(url, dest, source, progress)
    if os.path.getsize(dest) < 1024 * 100:
        os.remove(dest)
        raise RuntimeError("下载文件异常（过小），已取消更新")
    return dest


def _target_exe():
    """当前程序的可执行文件路径；开发模式下为 None（不替换 python.exe）。"""
    if not getattr(sys, "frozen", False):
        return None
    return os.path.abspath(sys.executable)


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
        # 通知 Windows 刷新图标缓存，避免任务栏仍显示旧版本图标。
        try:
            ctypes.windll.shell32.SHChangeNotify(
                0x08000000, 0x1000, None, None)  # SHCNE_ASSOCCHANGED
        except Exception:
            pass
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
