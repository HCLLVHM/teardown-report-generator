# -*- coding: utf-8 -*-
import sys
sys.path.insert(0, r"E:/Python/拆机报告自动生成软件/V1.4")
from core import excel_meta, config, pipeline
book = excel_meta.read_meta_file(r"E:/Python/拆机报告自动生成软件/V1.4/tests/record_sample.xlsx")
print("sheets", book.sheets, "raw", book.raw_count)
print("sn keys", list(book.sn_rows.keys()))
for k, v in book.sn_rows.items():
    print(k, "->", {x: v[x] for x in ("model", "project", "result", "customer") if x in v})
print("bom keys", list(book.bom.keys()), "counts", [len(v) for v in book.bom.values()])
print("notes keys", list(book.notes.keys()))
cfg = config.load_config(r"E:/Python/拆机报告自动生成软件/V1.4/none.json")
data = pipeline.load_records(r"E:/Python/拆机报告自动生成软件/软件/photo", r"E:/Python/拆机报告自动生成软件/V1.4/tests/record_sample.xlsx", cfg)
print("stats", data["stats"])
for r in data["records"]:
    print(r.sn, "meta", r.meta, "bom", len(r.bom), "notes", len(r.notes))
