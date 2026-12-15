# -*- coding: utf-8 -*-
import sys, time, tkinter as tk
from pathlib import Path
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
import importlib.util
spec = importlib.util.spec_from_file_location("gen", str(ROOT / "拆机报告生成器.py"))
gen = importlib.util.module_from_spec(spec)
spec.loader.exec_module(gen)

root = tk.Tk()
app = gen.App(root, config_path=str(ROOT / "tests" / "none_cfg.json"))
for code in ("en", "vi", "zh"):
    app._lang_combo.current(gen.LANG_INDEX[code])
    app._on_lang_change()
    root.update()
    labels = []
    def walk(w):
        for c in w.winfo_children():
            try:
                if c.winfo_class() in ("TLabelframe", "TLabel", "TButton", "TRadiobutton", "TCheckbutton"):
                    labels.append(str(c.cget("text")))
            except Exception:
                pass
            walk(c)
    walk(root)
    print(code, "title=", root.title(), "| sample:", labels[1:5])
    print("   start btn:", app.btn_start.cget("text"), "| help title:", app.tr("help_title"))
root.destroy()
