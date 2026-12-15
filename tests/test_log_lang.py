# -*- coding: utf-8 -*-
"""生成日志跟随界面语言：用法 py tests/test_log_lang.py en|vi|zh"""
import sys, time, importlib.util, tkinter as tk
from pathlib import Path
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
lang = (sys.argv[1] if len(sys.argv) > 1 else "en").lower()
spec = importlib.util.spec_from_file_location("gen", str(ROOT / "拆机报告生成器.py"))
gen = importlib.util.module_from_spec(spec)
spec.loader.exec_module(gen)
root = tk.Tk()
app = gen.App(root, config_path=str(ROOT / "tests" / "none_cfg.json"))
app._lang_combo.current(gen.LANG_INDEX[lang])
app._on_lang_change()
app.var_photo.set(str(ROOT / "examples" / "demo-photos"))
app.var_template.set(str(ROOT / "背景.pptx"))
app.var_output.set(str(ROOT / "tests" / ("log_%s.pptx" % lang)))
app.var_excel.set(str(ROOT / "tests" / "record_sample.xlsx"))
app.var_report_lang.set("English")
app.var_mode.set("single")
app.var_open.set(False)
app.start()
t0 = time.time()
while time.time() - t0 < 75 and not app.results and app.running:
    root.update()
    time.sleep(0.05)
root.update()
log = app.log.get("1.0", "end")
print("elapsed %.1fs results %d" % (time.time() - t0, len(app.results)))
print("status:", app.var_status.get())
print("tail:", [l for l in log.strip().splitlines()[-6:]])
marks = {"en": ["Cover", "Saving"], "vi": ["Trang bìa", "Đang lưu"], "zh": ["封面", "保存"]}[lang]
bad = {"en": ["封面", "保存", "明细"], "vi": ["封面", "保存"], "zh": ["Cover", "Saving"]}[lang]
for m in marks:
    assert m in log, "missing %r in log" % m
for b in bad:
    assert b not in log, "unexpected %r in log" % b
print("OK", lang)
root.destroy()
