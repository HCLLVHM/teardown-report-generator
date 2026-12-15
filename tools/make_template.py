# -*- coding: utf-8 -*-
"""生成 Excel 记录表模板（SN_List / Teardown_Record / BOM / 说明）。"""
from __future__ import annotations

import sys
from pathlib import Path

HEADER_BG = "2E6BE6"
SAMPLE = [
    {
        "SN": "DEMO-2026-0001",
        "Model": "Demo Speaker", "Project": "DEMO", "Project No.": "PRJ-DEMO-01",
        "P/N": "PN-DEMO-001", "Batch": "LOT-DEMO-A", "Stage": "DVT",
        "Test Date": "2026-12-01", "Tester": "Demo Tester", "Result": "Pass",
        "Customer": "Demo Customer", "Report No.": "", "Issue": "",
    },
    {
        "SN": "DEMO-2026-0002",
        "Model": "Demo Speaker", "Project": "DEMO", "Project No.": "PRJ-DEMO-01",
        "P/N": "PN-DEMO-002", "Batch": "LOT-DEMO-A", "Stage": "DVT",
        "Test Date": "2026-12-02", "Tester": "Demo Tester", "Result": "Pass",
        "Customer": "Demo Customer", "Report No.": "", "Issue": "",
    },
    {
        "SN": "DEMO-2026-0003",
        "Model": "Demo Speaker", "Project": "DEMO", "Project No.": "PRJ-DEMO-01",
        "P/N": "PN-DEMO-003", "Batch": "LOT-DEMO-A", "Stage": "DVT",
        "Test Date": "2026-12-03", "Tester": "Demo Tester", "Result": "Fail",
        "Customer": "Demo Customer", "Report No.": "",
        "Issue": "Bottom cover clip not seated",
    },
]

BOM_ROWS = [
    ["DEMO-2026-0001", "U1", "Main SoC", "DEMO-SOC-100", "Demo Semi", "1", ""],
    ["DEMO-2026-0001", "U2", "DDR4 4Gb", "DEMO-MEM-256", "Demo Memory", "1", ""],
    ["DEMO-2026-0001", "U3", "Wi-Fi 6 module", "DEMO-WIFI-6", "Demo Wireless", "1", ""],
    ["DEMO-2026-0001", "L1", "Speaker 2W", "DEMO-SPK-20", "Demo Audio", "2", ""],
    ["DEMO-2026-0001", "BT1", "Li-ion 5000mAh", "DEMO-BAT-50", "Demo Energy", "1", ""],
    ["DEMO-2026-0001", "J1", "FPC 24pin", "DEMO-FPC-24", "Demo Connector", "1", ""],
]

NOTE_ROWS = [
    ["DEMO-2026-0001", "1. Appearance", "No scratch on the housing; label intact", ""],
    ["DEMO-2026-0001", "2. Bottom cover", "6 screws, 2 clips; disassembled with plastic pry bar", ""],
    ["DEMO-2026-0001", "3. Battery", "Adhesive pull tab; no swelling", ""],
    ["DEMO-2026-0001", "4. Main board", "Shield can soldered; RF connector engaged", ""],
    ["DEMO-2026-0001", "5. Speaker chamber", "Sealing ring compressed but intact", "Watch in PVT"],
]

GUIDE = [
    ("拆机报告记录表 / Record sheet / Bảng ghi chép", ""),
    ("", ""),
    ("使用方法 / How to use / Cách dùng", "把本文件另存为项目记录表，填写 SN_List；需要时再填 Teardown_Record 与 BOM。程序按 SN 匹配，匹配不到不影响出报告。"),
    ("", "Save a copy, fill SN_List; optionally fill Teardown_Record and BOM. Rows are matched by SN."),
    ("", "Lưu bản sao, điền SN_List; có thể điền Teardown_Record và BOM. Dữ liệu được khớp theo SN."),
    ("", ""),
    ("列说明 / Columns", "SN 必填；其余列留空则不显示。列顺序可调整，表头可在前 10 行内。"),
    ("", "SN is required; empty cells are hidden. Column order is free, header may be within the first 10 rows."),
    ("", "SN là bắt buộc; ô trống sẽ ẩn. Thứ tự cột tùy ý, tiêu đề trong 10 dòng đầu."),
    ("", ""),
    ("支持的表头别名 / Header aliases", "Model=产品型号/型号/Mẫu；Project=测试项目/项目/Dự án；P/N=料号/物料编码；Batch=批次/批号/Lô；Stage=阶段；Tester=测试人/测试员；Result=结论/结果；Issue=问题摘要/问题描述"),
    ("", ""),
    ("报告编号 / Report No.", "留空时按程序里的规则自动生成（默认 TR-{yyyymmdd}-{seq:03d}）。"),
    ("", "Leave empty to auto-generate from the rule (default TR-{yyyymmdd}-{seq:03d})."),
    ("", ""),
    ("BOM 表", "SN 列可选：留空表示归属上一行 SN；至少填 RefDes 或 Part Number。"),
    ("Teardown_Record", "SN / Item / Detail / Remark，逐条记录拆机步骤与发现。"),
]


def build(path, sample: bool = True):
    from openpyxl import Workbook
    from openpyxl.comments import Comment
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "SN_List"
    cols = list(SAMPLE[0].keys())
    ws.append(cols)
    if sample:
        for row in SAMPLE:
            ws.append([row.get(c, "") for c in cols])
    for i, name in enumerate(cols, 1):
        cell = ws.cell(row=1, column=i)
        cell.fill = PatternFill("solid", fgColor=HEADER_BG)
        cell.font = Font(color="FFFFFF", bold=True, size=10)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = max(12, min(30, len(name) * 2 + 6))
        cell.comment = Comment("必填 / required" if name == "SN" else "可选 / optional", "generator")
    for r in range(2, ws.max_row + 1):
        ws.row_dimensions[r].height = 20
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:%s%d" % (get_column_letter(len(cols)), ws.max_row)

    ws2 = wb.create_sheet("Teardown_Record")
    cols2 = ["SN", "Item", "Detail", "Remark"]
    ws2.append(cols2)
    if sample:
        for row in NOTE_ROWS:
            ws2.append(row)
    _style_header(ws2, cols2)

    ws3 = wb.create_sheet("BOM")
    cols3 = ["SN", "RefDes", "Description", "Part Number", "Manufacturer", "Qty", "Remark"]
    ws3.append(cols3)
    if sample:
        for row in BOM_ROWS:
            ws3.append(row)
    _style_header(ws3, cols3)

    ws4 = wb.create_sheet("说明 Guide")
    for a, b in GUIDE:
        ws4.append([a, b])
    ws4.column_dimensions["A"].width = 46
    ws4.column_dimensions["B"].width = 110
    for row in ws4.iter_rows(min_row=1, max_row=ws4.max_row):
        row[0].font = Font(bold=True, size=10)
        row[1].font = Font(size=10)
        row[1].alignment = Alignment(wrap_text=True, vertical="top")

    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def _style_header(ws, cols):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    for i, name in enumerate(cols, 1):
        cell = ws.cell(row=1, column=i)
        cell.fill = PatternFill("solid", fgColor=HEADER_BG)
        cell.font = Font(color="FFFFFF", bold=True, size=10)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        width = {"SN": 30, "Item": 24, "Detail": 60, "Remark": 24,
                 "Description": 34, "Part Number": 22, "Manufacturer": 20}.get(name, 14)
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A2"


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else "模板/拆机报告记录模板.xlsx"
    print(build(out))
