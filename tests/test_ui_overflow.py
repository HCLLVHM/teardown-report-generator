# -*- coding: utf-8 -*-
"""布局溢出审计：不同 DPI 缩放与窗口尺寸下，设置区控件不得超出画布。"""
import sys, time, importlib.util, tkinter as tk
from pathlib import Path
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
spec = importlib.util.spec_from_file_location("gen", str(ROOT / "拆机报告生成器.py"))
gen = importlib.util.module_from_spec(spec)
spec.loader.exec_module(gen)

def walk(w):
    for c in w.winfo_children():
        yield c
        yield from walk(c)

bad_total = 0
for scaling in (1.0, 1.5, 2.0):
    for geom in ("900x720", "1000x960"):
        root = tk.Tk()
        root.tk.call("tk", "scaling", scaling)
        app = gen.App(root, config_path=str(ROOT / "tests" / "none_cfg.json"))
        root.geometry(geom)
        for _ in range(25):
            root.update(); time.sleep(0.008)
        cw = app.canvas.winfo_width()
        cx = app.canvas.winfo_rootx()
        bad = []
        for wdg in walk(app.settings):
            if not wdg.winfo_ismapped():
                continue
            right = wdg.winfo_rootx() - cx + wdg.winfo_width()
            if right > cw + 2:
                bad.append((wdg.winfo_class(), wdg.winfo_rootx() - cx, wdg.winfo_width(), right))
        print("scaling", scaling, geom, "canvas", cw, "overflow", len(bad), bad[:4])
        bad_total += len(bad)
        root.destroy()
print("BAD", bad_total)
assert bad_total == 0
print("OK")
