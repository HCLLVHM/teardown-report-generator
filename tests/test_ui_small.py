# -*- coding: utf-8 -*-
"""720p 小屏布局：控件不越界、底部按钮可见。"""
import sys, time, importlib.util, tkinter as tk
from pathlib import Path
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
spec = importlib.util.spec_from_file_location("gen", str(ROOT / "拆机报告生成器.py"))
gen = importlib.util.module_from_spec(spec)
spec.loader.exec_module(gen)
for geom in ("900x720", "1000x720", "1000x960"):
    root = tk.Tk()
    app = gen.App(root, config_path=str(ROOT / "tests" / "none_cfg.json"))
    root.geometry(geom)
    for _ in range(20):
        root.update(); time.sleep(0.01)
    w, h = root.winfo_width(), root.winfo_height()
    by = app.bottom.winfo_rooty() - root.winfo_rooty()
    print(geom, "->", w, h, "body", app.body.winfo_height(),
          "bottom_y", by, "bottom_h", app.bottom.winfo_height(),
          "canvas", app.canvas.winfo_height())
    assert by + app.bottom.winfo_height() <= h + 1, "bottom clipped"
    assert app.canvas.winfo_height() >= 150, app.canvas.winfo_height()
    assert app.btn_start.winfo_ismapped(), "primary button hidden"
    assert app.btn_start.winfo_rooty() - root.winfo_rooty() + app.btn_start.winfo_height() <= h + 1
    root.destroy()
print("OK")
