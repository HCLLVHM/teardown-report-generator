# -*- coding: utf-8 -*-
import os, sys, time, importlib.util
import tkinter as tk
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
spec = importlib.util.spec_from_file_location("gen", os.path.join(ROOT, "拆机报告生成器.py"))
gen = importlib.util.module_from_spec(spec); spec.loader.exec_module(gen)
cfg = os.path.join(ROOT, "tests", "ui3_cfg.json")
if os.path.exists(cfg): os.remove(cfg)
root = tk.Tk(); app = gen.App(root, config_path=cfg)
root.update(); time.sleep(0.3); root.update()
def dump(tag):
    print(tag, "win", root.winfo_height(), "body", app.body.winfo_height(),
          "bottom", app.bottom.winfo_reqheight(), "need", app.settings.winfo_reqheight(),
          "canvas", app.canvas.winfo_height(), "log", app.log.winfo_height(),
          "vbar", app.vbar.winfo_ismapped())
dump("open(default)")
app._toggle_advanced(); root.update(); time.sleep(0.3); root.update()
dump("closed")
app._toggle_advanced(); root.update(); time.sleep(0.3); root.update()
dump("open2")
print("results-keys", [type(x) for x in (app.results[0] if app.results else [])])
root.destroy()
