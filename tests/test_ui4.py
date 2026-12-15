# -*- coding: utf-8 -*-
import os, sys, time, importlib.util
import tkinter as tk
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
spec = importlib.util.spec_from_file_location("gen", os.path.join(ROOT, "拆机报告生成器.py"))
gen = importlib.util.module_from_spec(spec); spec.loader.exec_module(gen)
cfg = os.path.join(ROOT, "tests", "ui4_cfg.json")
if os.path.exists(cfg): os.remove(cfg)
root = tk.Tk(); app = gen.App(root, config_path=cfg)
root.update(); time.sleep(0.4); root.update()
def dump(tag):
    lc = app.log.master          # inner
    outer = lc.master
    print(tag, "dbg", getattr(app, "_dbg", None), "canvas", app.canvas.winfo_height(),
          "holder", app.log_holder.winfo_height(), "outer", outer.winfo_height(),
          "inner", lc.winfo_height(), "log", app.log.winfo_height())
dump("A")
app._toggle_advanced(); root.update(); time.sleep(0.4); root.update(); dump("B")
app._toggle_advanced(); root.update(); time.sleep(0.4); root.update(); dump("C")
root.destroy()
