# -*- coding: utf-8 -*-
"""检查：帮助文本非空、设置区收起/展开高度、日志区高度、手动 3x3 排版页数。"""
import os, sys, time, glob
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import tkinter as tk
from tkinter import ttk
import importlib.util

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
spec = importlib.util.spec_from_file_location("gen", os.path.join(ROOT, "拆机报告生成器.py"))
gen = importlib.util.module_from_spec(spec)
spec.loader.exec_module(gen)

cfg = os.path.join(ROOT, "tests", "ui2_cfg.json")
if os.path.exists(cfg):
    os.remove(cfg)
root = tk.Tk()
app = gen.App(root, config_path=cfg)
root.update()

# 1) 帮助窗口文本
app.show_help()
root.update()
texts = []
for w in root.winfo_children():
    if isinstance(w, tk.Toplevel):
        for c in w.winfo_children():
            for cc in c.winfo_children():
                if isinstance(cc, tk.Text):
                    texts.append(cc.get("1.0", "end"))
if not texts:
    for w in root.winfo_children():
        if isinstance(w, tk.Text):
            texts.append(w.get("1.0", "end"))
help_len = max([len(t.strip()) for t in texts] or [0])
print("help_chars", help_len)
for w in list(root.winfo_children()):
    if isinstance(w, tk.Toplevel):
        w.destroy()
root.update()

# 2) 收起/展开时设置区与日志高度
app._advanced_open = False
app._toggle_advanced(); root.update(); time.sleep(0.2); root.update()
h_closed_settings = app.canvas.winfo_height()
h_closed_log = app.log.winfo_height()
app._advanced_open = True
app._toggle_advanced(); root.update(); time.sleep(0.2); root.update()
h_open_settings = app.canvas.winfo_height()
h_open_log = app.log.winfo_height()
print("settings closed/open", h_closed_settings, h_open_settings)
print("log closed/open", h_closed_log, h_open_log)
print("scrollbar visible closed/open", app.vbar.winfo_ismapped())

# 3) 手动 3x3 生成
app.var_photo.set(os.path.join(ROOT, "examples", "demo-photos"))
app.var_excel.set("")
app.var_output.set(os.path.join(ROOT, "tests", "ui2_manual.pptx"))
app.var_layout_mode.set("fixed")
app.var_cols.set("3")
app.var_rows.set("3")
app._on_layout_mode()
print("per_page now", app.var_per_page.get())
app.start()
t0 = time.time()
while time.time() - t0 < 180:
    root.update()
    if app.results:
        break
    time.sleep(0.1)
print("status", app.var_status.get())
print("results", [(os.path.basename(r.get("file", "")), r.get("pages"), r.get("photos")) for r in app.results])
print("log_tail", app.log.get("1.0", "end").strip().splitlines()[-4:])
app.destroy() if hasattr(app, "destroy") else None
try:
    root.destroy()
except Exception:
    pass
