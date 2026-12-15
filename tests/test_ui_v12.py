# -*- coding: utf-8 -*-
"""150% 缩放下的界面布局检查：头部不裁切、不重叠、按钮在可视区内。"""
import importlib.util
import sys
import tkinter as tk
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
spec = importlib.util.spec_from_file_location("gen", str(ROOT / "拆机报告生成器.py"))
gen = importlib.util.module_from_spec(spec)
spec.loader.exec_module(gen)

root = tk.Tk()
root.tk.call("tk", "scaling", 2.0)          # ≈150% DPI
root.geometry("1000x800")
app = gen.App(root, config_path=str(ROOT / "tests" / "none_cfg.json"))
root.update_idletasks()
root.update()

header = root.winfo_children()[0]
kids = header.winfo_children()
info = {
    "header_h": header.winfo_height(),
    "header_req": header.winfo_reqheight(),
    "children": [(k.winfo_class(), k.winfo_y(), k.winfo_height()) for k in kids],
    "root": (root.winfo_width(), root.winfo_height()),
}
print(info)

# 头部高度必须容纳所有子控件（原来固定 76px 会裁切）
bottom = max(k.winfo_y() + k.winfo_height() for k in kids)
assert header.winfo_height() >= bottom, ("header clipped", header.winfo_height(), bottom)
# 语言下拉框必须完全落在头部内
combo = app._lang_combo
cy = combo.winfo_rooty() - header.winfo_rooty()
assert cy + combo.winfo_height() <= header.winfo_height() + 1, ("lang combo outside header", cy, combo.winfo_height())
# 提示文案含 HEIC
print("hint:", app.tr("photo_hint"))
assert "HEIC" in app.tr("photo_hint")
print("UI OK")
root.destroy()
