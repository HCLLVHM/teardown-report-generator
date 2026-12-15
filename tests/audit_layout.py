# -*- coding: utf-8 -*-
import sys, tkinter as tk
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import importlib.util
spec = importlib.util.spec_from_file_location("gen", Path(__file__).resolve().parent.parent / "拆机报告生成器.py")
gen = importlib.util.module_from_spec(spec); spec.loader.exec_module(gen)
root = tk.Tk()
app = gen.App(root, config_path=Path(__file__).resolve().parent / "none_cfg.json")
def check():
    hdr = root.winfo_children()[0]
    print("header h", hdr.winfo_height())
    for ch in hdr.winfo_children():
        print("  ", ch.winfo_class(), "x", ch.winfo_x(), "y", ch.winfo_y(), "w", ch.winfo_width(), "h", ch.winfo_height())
    print("icon small", app._header_icon.width() if app._header_icon else None)
    print("lang value", app._lang_combo.get(), "x", app._lang_combo.winfo_rootx()-root.winfo_rootx())
    root.destroy()
root.after(900, check)
root.mainloop()
