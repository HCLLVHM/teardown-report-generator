# -*- coding: utf-8 -*-
"""取消生成 + V1.4 完成后主按钮保持生成的回归测试。"""
import importlib.util
import sys
import time
import tkinter as tk
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
spec = importlib.util.spec_from_file_location("gen", str(ROOT / "拆机报告生成器.py"))
gen = importlib.util.module_from_spec(spec)
spec.loader.exec_module(gen)

root = tk.Tk()
app = gen.App(root, config_path=str(ROOT / "tests" / "none_cfg.json"))
app.var_photo.set(r"E:/Python/拆机报告自动生成软件/软件/photo")
app.var_output.set(str(ROOT / "tests" / "cancel_out.pptx"))
app.var_open.set(False)
root.update()

app.start()
assert app.running, "start did not run"
for _ in range(30):
    root.update()
    time.sleep(0.05)
app._cancel()
deadline = time.time() + 60
while app.running and time.time() < deadline:
    root.update()
    time.sleep(0.1)
print("status:", app.var_status.get())
print("btn:", app.btn_start.cget("text"))
assert not app.running
assert app.btn_start.cget("text") == app.tr("start")
assert "取消" in app.var_status.get() or "cancelled" in app.var_status.get().lower() or "hủy" in app.var_status.get().lower()

# 正常生成后主按钮应保持「生成报告」，打开报告为独立按钮
app.var_output.set(str(ROOT / "tests" / "cancel_out2.pptx"))
app.start()
deadline = time.time() + 180
while app.running and time.time() < deadline:
    root.update()
    time.sleep(0.1)
print("done status:", app.var_status.get())
print("done btn:", app.btn_start.cget("text"))
assert app.btn_start.cget("text") == app.tr("start"), app.btn_start.cget("text")
assert str(app.btn_open_report.cget("state")) == "normal"
print("CANCEL OK")
root.destroy()
