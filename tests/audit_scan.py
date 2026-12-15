# -*- coding: utf-8 -*-
import sys, tkinter as tk
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import importlib.util
spec = importlib.util.spec_from_file_location("gen", Path(__file__).resolve().parent.parent / "拆机报告生成器.py")
gen = importlib.util.module_from_spec(spec); spec.loader.exec_module(gen)
root = tk.Tk()
app = gen.App(root, config_path=Path(__file__).resolve().parent / "none_cfg.json")
app.var_photo.set(str(Path(__file__).resolve().parent.parent / "examples" / "demo-photos"))
def check():
    print("label:", app.lbl_scan.cget("text"))
    print("queue empty:", app.queue.empty())
    root.destroy()
root.after(9000, check)
root.mainloop()
