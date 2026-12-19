# -*- coding: utf-8 -*-
"""记录表边界测试：日期单元格、部分 SN 匹配、歧义、BOM/备注、默认值。"""
import sys, datetime, shutil
from pathlib import Path
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from openpyxl import Workbook
from core import excel_meta
from core.model import Record

tmp = ROOT / "tests" / "tmp_meta"
if tmp.exists():
    shutil.rmtree(tmp)
tmp.mkdir(parents=True)

wb = Workbook()
ws = wb.active
ws.title = "SN列表"
ws.append(["序列号", "型号", "测试日期", "结论", "客户", "问题描述"])
ws.append(["261102009-F85C2495417C0", "Tito", datetime.datetime(2026, 12, 5), "通过", "ACME", ""])
ws.append(["261102012F85C2", "Tito", datetime.datetime(2026, 12, 6, 13, 30), "Fail", "", "scratch"])
bom = wb.create_sheet("BOM")
bom.append(["序列号", "位号", "描述", "料号", "数量"])
bom.append(["261102013-F85C24951A887", "U1", "SoC", "PN-1", 1])
note = wb.create_sheet("拆机记录")
note.append(["序列号", "项目", "详情", "备注"])
note.append(["261102013-F85C24951A887", "Bottom cover", "6 screws", "ok"])
p1 = tmp / "meta1.xlsx"
wb.save(p1)

recs = [Record(sn="261102009-F85C2495417C0"), Record(sn="261102012-F85C249524385"),
        Record(sn="261102013-F85C24951A887")]
book = excel_meta.read_meta_file(str(p1), "zh")
stats = excel_meta.apply_meta(recs, book, {"customer": "DEF", "tester": "Tester A", "ui_lang": "zh"})
print("stats1", stats)
print("date1", recs[0].meta.get("test_date"), "date2", recs[1].meta.get("test_date"))
print("meta1", recs[0].meta)
print("meta2 result", recs[1].meta.get("result"), "customer2", recs[1].meta.get("customer"))
print("bom3", len(recs[2].bom), "notes3", len(recs[2].notes))
assert recs[0].meta.get("test_date") == "2026-12-05", recs[0].meta
assert recs[1].meta.get("test_date") == "2026-12-06", recs[1].meta
assert recs[1].meta.get("result") == "Fail"
assert recs[1].meta.get("customer") == "DEF"
assert len(recs[2].bom) == 1 and len(recs[2].notes) == 1
assert stats["matched"] == 2 and stats["missed"] == 1 and stats["ambiguous"] == 0, stats

# 歧义：一个 SN 同时包含两个等长候选
wb2 = Workbook()
ws2 = wb2.active
ws2.title = "SN_List"
ws2.append(["SN", "Test Date"])
ws2.append(["ABC12345", datetime.datetime(2026, 12, 7)])
ws2.append(["12345678", datetime.datetime(2026, 12, 8)])
p2 = tmp / "meta2.xlsx"
wb2.save(p2)
rec = Record(sn="ABC12345678")
book2 = excel_meta.read_meta_file(str(p2), "en")
stats2 = excel_meta.apply_meta([rec], book2, {"ui_lang": "en"})
print("stats2", stats2)
print("warn2", book2.warnings)
assert stats2["ambiguous"] == 1, stats2
assert rec.meta.get("test_date") is None, rec.meta
assert book2.warnings, "ambiguous warning missing"

# EXIF 日期回填
photo = Path(r"E:/Python/拆机报告自动生成软件/软件/photo")
from core.photos import scan_photos
real = scan_photos(photo)
taken = [p.taken for r in real for p in r.photos if p.taken]
print("exif dates", sorted(set(taken))[:5], "count", len(taken))
print("OK")
