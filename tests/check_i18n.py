# -*- coding: utf-8 -*-
import sys, importlib.util
from pathlib import Path
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from core import i18n

ok = True
def diff(name, table):
    global ok
    base = set(table["zh"])
    for lang in ("en", "vi"):
        miss = base - set(table[lang])
        extra = set(table[lang]) - base
        if miss or extra:
            ok = False
            print("%s[%s] missing=%s extra=%s" % (name, lang, sorted(miss), sorted(extra)))
    print(name, "keys=", len(base))

diff("UI_TEXTS", i18n.UI_TEXTS)
diff("REPORT_TEXTS", i18n.REPORT_TEXTS)

spec = importlib.util.spec_from_file_location("gen", str(ROOT / "拆机报告生成器.py"))
gen = importlib.util.module_from_spec(spec); spec.loader.exec_module(gen)
diff("UI_T(gui)", gen.UI_T)
for lang in ("zh", "en", "vi"):
    print(lang, "grid", gen.UI_T[lang]["grid_result"].format(c=6, r=2, p=12),
          "| loaded", gen.UI_T[lang]["loaded"].format(n=3),
          "| match", gen.UI_T[lang]["match_stats"].format(matched=3, missed=0))
    print("   report", i18n.rt(lang, "img_placeholder"))
print("OK" if ok else "FAIL")
