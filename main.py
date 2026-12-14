# -*- coding: utf-8 -*-
"""钻孔柱状图计算机辅助成图系统 —— 程序入口。"""
import os
import sys
import traceback

# DPI 高频感知（Per-Monitor Awareness V2）：高分屏/多显示器下界面清晰、不模糊
if sys.platform == "win32":
    try:
        import ctypes
        ok = False
        # -4 = PER_MONITOR_AWARE_V2；-2 = PER_MONITOR_AWARE；1 = SYSTEM_AWARE
        for ctx in (-4, -2, -1):
            try:
                if ctypes.windll.user32.SetProcessDpiAwarenessContext(
                        ctypes.c_void_p(ctx)):
                    ok = True
                    break
            except Exception:
                pass
        if not ok:
            try:
                ctypes.windll.shcore.SetProcessDpiAwareness(2)
                ok = True
            except Exception:
                pass
        if not ok:
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:
                pass
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
            "GeologyHub.BoreholeLogSystem.1")
    except Exception:
        pass

os.environ.setdefault("EZDXF_DISABLE_C_EXT", "1")

BASE = os.path.dirname(os.path.abspath(
    sys.executable if getattr(sys, "frozen", False) else __file__))
if not getattr(sys, "frozen", False) and BASE not in sys.path:
    sys.path.insert(0, BASE)

LOG = os.path.join(BASE, "运行日志.txt")


def log(msg):
    try:
        with open(LOG, "a", encoding="utf-8") as f:
            f.write(str(msg).rstrip() + "\n")
    except Exception:
        pass


def main():
    try:
        module_arg = ""
        for item in sys.argv[1:]:
            if item.startswith("--run-module="):
                module_arg = item.split("=", 1)[1]
                break
        if module_arg == "hydro":
            from hydrocol.ui import App as HydroApp
            HydroApp().mainloop()
            return
        from borecol.ui import main as ui_main
        ui_main()
    except Exception:
        log(traceback.format_exc())
        raise


if __name__ == "__main__":
    main()
