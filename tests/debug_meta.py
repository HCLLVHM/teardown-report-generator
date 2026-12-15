# -*- coding: utf-8 -*-
from pathlib import Path
ROOT = Path(__file__).resolve().parent.parent
import sys
sys.path.insert(0, str(ROOT))
from core import excel_meta, config, pipeline
book = excel_meta.read_meta_file(str(ROOT / "tests" / "record_sample.xlsx"))
print("sheets", book.sheets, "raw", book.raw_count)
print("sn keys", list(book.sn_rows.keys()))
for k, v in book.sn_rows.items():
    print(k, "->", {x: v[x] for x in ("model", "project", "result", "customer") if x in v})
print("bom keys", list(book.bom.keys()), "counts", [len(v) for v in book.bom.values()])
print("notes keys", list(book.notes.keys()))
cfg = config.load_config(str(ROOT / "tests" / "none_cfg.json"))
data = pipeline.load_records(str(ROOT / "examples" / "demo-photos"), str(ROOT / "tests" / "record_sample.xlsx"), cfg)
print("stats", data["stats"])
for r in data["records"]:
    print(r.sn, "meta", r.meta, "bom", len(r.bom), "notes", len(r.notes))
