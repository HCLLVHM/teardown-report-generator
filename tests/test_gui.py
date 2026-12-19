# -*- coding: utf-8 -*-
"""GUI 无头冒烟：建界面 → 填路径 → 后台生成 → 轮询结果。"""
import sys, time, tkinter as tk
sys.path.insert(0, r"E:/Python/拆机报告自动生成软件/V1.4")
import importlib.util
spec = importlib.util.spec_from_file_location("gen", r"E:/Python/拆机报告自动生成软件/V1.4/拆机报告生成器.py")
gen = importlib.util.module_from_spec(spec)
spec.loader.exec_module(gen)

root = tk.Tk()
app = gen.App(root, config_path=r"E:/Python/拆机报告自动生成软件/V1.4/tests/none_cfg.json")
app.var_photo.set(r"E:/Python/拆机报告自动生成软件/软件/photo")
app.var_template.set(r"E:/Python/拆机报告自动生成软件/V1.4/背景.pptx")
app.var_output.set(r"E:/Python/拆机报告自动生成软件/V1.4/tests/gui_out.pptx")
app.var_excel.set(r"E:/Python/拆机报告自动生成软件/V1.4/tests/record_sample.xlsx")
app.var_report_lang.set("en")
app.var_mode.set("single")
app.var_per_page.set("12")
app.var_open.set(False)
app.start()
t0 = time.time()
while time.time() - t0 < 90:
    root.update()
    if app.results:
        break
    time.sleep(0.05)
log = app.log.get("1.0", "end")
print("elapsed %.1fs" % (time.time() - t0))
print("status:", app.var_status.get())
print("results:", [(r.get("file"), r.get("pages"), r.get("photos")) for r in app.results])
print("log tail:", log.strip().splitlines()[-3:])
root.destroy()
