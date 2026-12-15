# -*- coding: utf-8 -*-
"""per-sn：同名 SN 去重、cfg 模式生效、输出到同名文件夹。"""
import sys, shutil
from pathlib import Path
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from core import pipeline, config
from core.photos import scan_photos

tmp = ROOT / "tests" / "per_dup"
if tmp.exists():
    shutil.rmtree(tmp)
tmp.mkdir(parents=True)
cfg = config.load_config()
cfg.update({"ui_lang": "en", "report_lang": "en", "mode": "per_sn", "template": str(ROOT / "背景.pptx")})
cfg["_template_path"] = str(ROOT / "背景.pptx")
recs = scan_photos(str(ROOT / "examples" / "demo-photos"))
r1, r2 = recs[0], recs[1]
r2.sn = r1.sn
res = pipeline.generate([r1, r2], cfg, tmp / "deck.pptx", mode=None)
names = sorted(Path(x["file"]).name for x in res)
print("names", names)
assert len(res) == 2, res
assert names[0] != names[1]
assert any("_2.pptx" in n for n in names), names
assert Path(res[0]["file"]).parent.name == "deck", res[0]["file"]
print("OK")
