# -*- coding: utf-8 -*-
import sys
sys.path.insert(0, r"E:/Python/拆机报告自动生成软件/V1.4")
from core import i18n, layout, config, photos
from core.model import Record

print("langs", [l[0] for l in i18n.LANGS], "|", i18n.t("en", "start"), "|", i18n.rt("vi", "t_sn_list"))
print("split", layout.split_counts(13, 12), layout.split_counts(25, 12), layout.split_counts(12, 12), layout.split_counts(35, 16))
print("grid 11", layout.choose_grid(11, 12.69, 5.97, 0.1, 0.2, 0.75, 12))
print("grid 2 ", layout.choose_grid(2, 12.69, 5.97, 0.1, 0.2, 0.75, 12))
print("grid 16", layout.choose_grid(16, 12.69, 5.97, 0.1, 0.2, 0.75, 16))
rec = Record(sn="SN1", product="Tito", project="ENV2")
print("no ", config.format_report_no("TR-{project}-{yyyymmdd}-{seq:03d}", 7, rec, "ACME"))
print("no2", config.format_report_no("R{seq:02d}-{sn}-{customer}", 3, rec, "ACME"))
print("sanitize", config.sanitize_name('a/b:c*d?"<>| e'))
recs = photos.scan_photos(r"E:/Python/拆机报告自动生成软件/软件/photo")
for r in recs:
    print("rec", r.sn, "|", r.product, "|", r.project, "|", len(r.photos), "|", r.photos[0].fmt if r.photos else "")
cfg = dict(config.DEFAULT_CONFIG)
cfg["_area_w"] = 12.69
cfg["_area_h"] = 5.97
plans = layout.plan_pages(recs, cfg)
print("pages", len(plans), [(p.kind, p.part, len(p.photos), p.cols, p.rows) for p in plans])
