# -*- coding: utf-8 -*-
import sys, importlib.util, tkinter as tk, time, traceback
def log(*a):
    print(*a, flush=True)
from pathlib import Path
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
log("step0")
spec = importlib.util.spec_from_file_location("gen", str(ROOT / "拆机报告生成器.py"))
gen = importlib.util.module_from_spec(spec); spec.loader.exec_module(gen)
log("step1 module")
root = tk.Tk(); log("step2 tk")
app = gen.App(root, config_path=str(ROOT / "tests" / "none_cfg.json")); log("step3 app")
app.var_photo.set(str(ROOT / "examples" / "demo-photos"))
app.var_template.set(str(ROOT / "背景.pptx"))
app.var_output.set(str(ROOT / "tests" / "gui_out.pptx"))
app.var_excel.set(str(ROOT / "tests" / "record_sample.xlsx"))
log("step4 vars template_exists=", __import__("pathlib").Path(app.var_template.get()).exists())
try:
    app.start(); log("step5 start returned running=", app.running)
except Exception:
    log("start EXC"); traceback.print_exc()
t0=time.time()
while time.time()-t0 < 30:
    root.update(); time.sleep(0.05)
    if app.results: break
log("step6 done results=", len(app.results), "status=", app.var_status.get())
log("log=", repr(app.log.get("1.0","end"))[:300])
root.destroy(); log("step7")