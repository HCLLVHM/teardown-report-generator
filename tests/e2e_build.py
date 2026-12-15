# -*- coding: utf-8 -*-
import sys, time
from pathlib import Path
ROOT = str(Path(__file__).resolve().parent.parent)
sys.path.insert(0, ROOT)
from core import config, pipeline, i18n
from core.render import ReportBuilder

PHOTO = str(Path(ROOT) / "examples" / "demo-photos")
EXCEL = ROOT + "/tests/record_sample.xlsx"

def make_cfg(lang, mode="single"):
    cfg = config.load_config(ROOT + "/tests/none_cfg.json")
    cfg["_template_path"] = ROOT + "/背景.pptx"
    cfg["report_lang"] = lang
    cfg["mode"] = mode
    cfg["customer"] = ""
    cfg["tester"] = ""
    return cfg

for lang in ("en", "zh", "vi"):
    cfg = make_cfg(lang)
    data = pipeline.load_records(PHOTO, EXCEL, cfg)
    recs = data["records"]
    out = ROOT + "/tests/out_%s.pptx" % lang
    t0 = time.time()
    res = pipeline.generate(recs, cfg, out, progress=None)
    s = pipeline.summarize(recs, res)
    print(lang, "pages", s["pages"], "photos", s["photos"], "sns", s["sns"],
          "bytes", s["bytes"], "fail", len(s["failures"]), "%.1fs" % (time.time()-t0))
    print("   meta", [(r.sn[-6:], r.get("report_no"), r.get("result"), len(r.bom), len(r.notes)) for r in recs])

cfg = make_cfg("en", "per_sn")
data = pipeline.load_records(PHOTO, EXCEL, cfg)
out = ROOT + "/tests/per_sn/deck.pptx"
res = pipeline.generate(data["records"], cfg, out)
print("per_sn files", [r["file"] for r in res], "pages", sum(r["pages"] for r in res))

# 不带记录表
cfg = make_cfg("en")
data = pipeline.load_records(PHOTO, None, cfg)
res = pipeline.generate(data["records"], cfg, ROOT + "/tests/out_noexcel.pptx")
print("noexcel pages", sum(r["pages"] for r in res))

# 13 张分页 + 16/页
from core import layout
print("13 ->", layout.split_counts(13, 12), " 16/page 35 ->", layout.split_counts(35, 16))
