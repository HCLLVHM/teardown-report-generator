# -*- coding: utf-8 -*-
"""Capture real UI screenshots (client area only) for the illustrated manual."""
import ctypes, os, sys, time, traceback
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

import tkinter as tk
import win32con, win32gui, win32ui
from PIL import Image

OUT = ROOT / "docs" / "shots"
OUT.mkdir(parents=True, exist_ok=True)
PHOTO_REL = "examples/demo-photos"

import importlib.util
spec = importlib.util.spec_from_file_location("gen", str(ROOT / "拆机报告生成器.py"))
gen = importlib.util.module_from_spec(spec)
spec.loader.exec_module(gen)


def client_rect(hwnd):
    l, t, r, b = win32gui.GetClientRect(hwnd)
    sx, sy = win32gui.ClientToScreen(hwnd, (l, t))
    return sx, sy, r - l, b - t


def grab_client(hwnd, path):
    x, y, w, h = client_rect(hwnd)
    wl, wt, wr, wb = win32gui.GetWindowRect(hwnd)
    dx, dy = x - wl, y - wt
    if w <= 0 or h <= 0:
        raise RuntimeError("bad client rect")
    hwnd_dc = win32gui.GetWindowDC(hwnd)
    src = win32ui.CreateDCFromHandle(hwnd_dc)
    mem = src.CreateCompatibleDC()
    bmp = win32ui.CreateBitmap()
    bmp.CreateCompatibleBitmap(src, w, h)
    mem.SelectObject(bmp)
    mem.BitBlt((0, 0), (w, h), src, (dx, dy), win32con.SRCCOPY)
    tmp = str(path) + ".bmp"
    bmp.SaveBitmapFile(mem, tmp)
    mem.DeleteDC()
    win32gui.ReleaseDC(hwnd, hwnd_dc)
    Image.open(tmp).save(str(path), "PNG")
    Path(tmp).unlink()
    return w, h


def find_main(root):
    cur = root.winfo_id()
    best = cur
    for _ in range(4):
        p = win32gui.GetParent(cur)
        if not p:
            break
        cur = p
        best = p
        if win32gui.GetWindowText(p).startswith("拆机"):
            return p
    return best


def pump(root, seconds):
    end = time.time() + seconds
    while time.time() < end:
        root.update()
        time.sleep(0.03)


def main():
    os.chdir(ROOT)
    root = tk.Tk()
    app = gen.App(root, config_path=str(ROOT / "examples" / "_shot_cfg.json"))
    app.var_photo.set(PHOTO_REL)
    app.var_customer.set("Demo Customer")
    app.var_tester.set("Demo Tester")
    out_default = "examples/demo-report.pptx"
    app.var_template.set("背景.pptx")
    app.var_output.set(out_default)
    root.update()
    pump(root, 3.5)
    hwnd = find_main(root)
    win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
    try:
        win32gui.SetForegroundWindow(hwnd)
    except Exception:
        pass
    pump(root, 0.7)
    print("main", grab_client(hwnd, OUT / "ui-main-zh.png"))

    # completed run
    demo = ROOT / out_default
    if demo.exists():
        demo.unlink()
    app.var_output.set(out_default)
    app.start()
    deadline = time.time() + 120
    while app.running and time.time() < deadline:
        pump(root, 0.3)
    pump(root, 1.2)
    try:
        app.log.yview_moveto(0.0)
    except Exception:
        pass
    pump(root, 0.3)
    print("done", grab_client(hwnd, OUT / "ui-done-zh.png"))
    app.var_output.set(out_default)

    # advanced / more settings
    if not app._advanced_open:
        app._toggle_advanced()
    pump(root, 0.8)
    try:
        total = max(1, app.settings.winfo_reqheight())
        app.canvas.yview_moveto(max(0.0, app.adv_frame.winfo_y() / total - 0.01))
    except Exception:
        app.canvas.yview_moveto(1.0)
    pump(root, 0.9)
    print("adv", grab_client(hwnd, OUT / "ui-settings-zh.png"))
    app.canvas.yview_moveto(0.0)
    pump(root, 0.3)

    # help window
    app.show_help()
    pump(root, 1.5)
    pid = ctypes.windll.kernel32.GetCurrentProcessId()
    help_hwnd = [0]
    def cb(h, acc):
        if not win32gui.IsWindowVisible(h):
            return True
        if h == hwnd:
            return True
        p = ctypes.c_ulong()
        ctypes.windll.user32.GetWindowThreadProcessId(h, ctypes.byref(p))
        if p.value != pid:
            return True
        l, t, r, b = win32gui.GetWindowRect(h)
        if (r - l) > 400 and (b - t) > 300:
            help_hwnd[0] = h
        return True
    win32gui.EnumWindows(cb, None)
    if help_hwnd[0]:
        try:
            win32gui.SetForegroundWindow(help_hwnd[0])
        except Exception:
            pass
        pump(root, 0.9)
        print("help", grab_client(help_hwnd[0], OUT / "ui-help-zh.png"))
        win32gui.PostMessage(help_hwnd[0], win32con.WM_CLOSE, 0, 0)
        pump(root, 0.4)

    # english (collapsed state, scrolled to top)
    if app._advanced_open:
        app._toggle_advanced()
    app.var_output.set(out_default)
    try:
        app._log_clear()
    except Exception:
        pass
    try:
        app.var_status.set(app.tr("ready"))
    except Exception:
        pass
    app.canvas.yview_moveto(0.0)
    pump(root, 0.5)
    try:
        idx = [i for i, code in enumerate(["zh", "en", "vi"]) if code == "en"][0]
        app._lang_combo.current(idx)
        app._on_lang_change()
    except Exception:
        pass
    pump(root, 1.2)
    print("en", grab_client(hwnd, OUT / "ui-main-en.png"))

    root.destroy()
    print("done")


if __name__ == "__main__":
    try:
        main()
    except Exception:
        traceback.print_exc()
        sys.exit(1)
