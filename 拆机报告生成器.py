# -*- coding: utf-8 -*-
"""拆机报告生成器 V1.4 —— 图形界面（图标 / 默认值 / 一键生成 / 三语）。

用法：
    python 拆机报告生成器.py            打开界面
    python 拆机报告生成器.py --help     参数说明
"""
from __future__ import annotations

import argparse
import ctypes
import json
import os
import queue
import subprocess
import sys
import threading
import time
import traceback
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

from core import VERSION, health, i18n, pipeline, template as tplmod
from core.config import app_dir, bundled_dir, find_template, load_config, save_user_config
from core.config import config_path as user_config_path
from core.i18n import normalize_lang
from core.photos import scan_photos

APP_TITLE = "拆机报告生成器"
APP_ID = "LuxshareICT.TeardownReportGenerator"
PER_PAGE_CHOICES = ["6", "9", "12", "16"]
LANG_CODES = [code for code, _ in i18n.LANGS]
LANG_INDEX = {code: i for i, code in enumerate(LANG_CODES)}
ACCENT = "#2E6BE6"
ACCENT_DARK = "#1F52C0"
BG = "#F5F7FB"

UI_T = {
    "zh": dict(
        layout_label="照片排版",
        layout_auto="自动",
        layout_fixed="手动",
        subtitle="照片 + 记录表 → 拆机报告 PPT",
        lang="界面语言",
        grp_source="① 照片文件夹",
        photo_label="照片根目录",
        photo_hint="目录结构：型号 / 测试项目 / SN码 / 照片（也支持只有 SN / 照片）；JPG / PNG / HEIC，HEIC 自动转换",
        browse="浏览…",
        grp_report="② 报告设置",
        mode_label="输出方式",
        mode_single="合并为一个 PPT（推荐）",
        mode_per_sn="每个 SN 一份",
        report_lang="报告语言",
        per_page="每页照片上限",
        per_page_unit="张",
        opt_cover="封面页",
        opt_summary="SN 清单页",
        opt_info="SN 明细页",
        opt_bom="BOM 页（有数据才生成）",
        opt_caption="显示照片文件名",
        opt_compress="压缩大图（推荐）",
        opt_open="完成后打开输出目录",
        grp_meta="报告信息（可选，留空则用默认值）",
        customer="客户",
        tester="测试人",
        rule="报告编号规则",
        rule_hint="占位符：{date} {yyyymmdd} {project} {model} {customer} {sn} {seq} {seq:03d}",
        seq="起始序号",
        excel="记录表（可选）",
        excel_none="不使用记录表",
        template="PPT 模板",
        output="输出文件",
        more="更多设置 ▾",
        less="收起设置 ▴",
        start="生成报告",
        open_out="打开输出目录",
        help="使用说明",
        reset="恢复默认",
        ready="就绪：选好照片文件夹后点「生成报告」即可",
        scanning="正在扫描照片…",
        scan_done="已识别 {sns} 个 SN · {photos} 张照片",
        scan_none="该文件夹里没有可直接使用的照片",
        need_photo="请先选择照片文件夹",
        missing_photo="照片文件夹不存在：\n{path}",
        running="正在生成…",
        done="完成：{pages} 页 · {photos} 张照片 · {sns} 个 SN",
        failed="生成失败：{msg}",
        log_title="运行日志",
        help_title="使用说明",
        auto="已自动填好默认值，可直接点击「生成报告」",
    ),
    "en": dict(
        layout_label="Photo layout",
        layout_auto="Auto",
        layout_fixed="Fixed",
        subtitle="Photos + record sheet → teardown report PPT",
        lang="Language",
        grp_source="1. Photo folder",
        photo_label="Photo root",
        photo_hint="Layout: model / project / SN / photos (SN / photos also works); JPG / PNG / HEIC, HEIC auto-converted",
        browse="Browse…",
        grp_report="2. Report settings",
        mode_label="Output",
        mode_single="One merged PPT (recommended)",
        mode_per_sn="One PPT per SN",
        report_lang="Report language",
        per_page="Photos per page",
        per_page_unit="",
        opt_cover="Cover page",
        opt_summary="SN list page",
        opt_info="SN detail pages",
        opt_bom="BOM page (if data exists)",
        opt_caption="Show file names",
        opt_compress="Compress large photos",
        opt_open="Open output when done",
        grp_meta="Report info (optional, defaults apply)",
        customer="Customer",
        tester="Tester",
        rule="Report number rule",
        rule_hint="Placeholders: {date} {yyyymmdd} {project} {model} {customer} {sn} {seq} {seq:03d}",
        seq="Start seq.",
        excel="Record sheet (optional)",
        excel_none="No record sheet",
        template="PPT template",
        output="Output file",
        more="More settings",
        less="Hide settings",
        start="Generate report",
        open_out="Open output folder",
        help="Help",
        reset="Reset defaults",
        ready="Ready: pick a photo folder and press Generate report",
        scanning="Scanning photos…",
        scan_done="{sns} SNs · {photos} photos found",
        scan_none="No usable photos found in this folder",
        need_photo="Please choose a photo folder first",
        missing_photo="Photo folder not found:\n{path}",
        running="Generating…",
        done="Done: {pages} pages · {photos} photos · {sns} SNs",
        failed="Failed: {msg}",
        log_title="Log",
        help_title="Help",
        auto="Defaults are filled in — just press Generate report",
    ),
    "vi": dict(
        layout_label="Bố cục ảnh",
        layout_auto="Tự động",
        layout_fixed="Thủ công",
        subtitle="Ảnh + bảng ghi → báo cáo tháo máy PPT",
        lang="Ngôn ngữ",
        grp_source="1. Thư mục ảnh",
        photo_label="Thư mục ảnh gốc",
        photo_hint="Cấu trúc: model / dự án / SN / ảnh (SN / ảnh cũng được); JPG / PNG / HEIC, HEIC tự chuyển đổi",
        browse="Chọn…",
        grp_report="2. Cài đặt báo cáo",
        mode_label="Đầu ra",
        mode_single="Một PPT gộp (khuyến nghị)",
        mode_per_sn="Mỗi SN một PPT",
        report_lang="Ngôn ngữ báo cáo",
        per_page="Ảnh tối đa mỗi trang",
        per_page_unit="",
        opt_cover="Trang bìa",
        opt_summary="Trang danh sách SN",
        opt_info="Trang chi tiết SN",
        opt_bom="Trang BOM (nếu có dữ liệu)",
        opt_caption="Hiện tên tệp ảnh",
        opt_compress="Nén ảnh lớn",
        opt_open="Mở thư mục khi xong",
        grp_meta="Thông tin báo cáo (tùy chọn)",
        customer="Khách hàng",
        tester="Người kiểm tra",
        rule="Quy tắc số báo cáo",
        rule_hint="Biến: {date} {yyyymmdd} {project} {model} {customer} {sn} {seq} {seq:03d}",
        seq="Số bắt đầu",
        excel="Bảng ghi (tùy chọn)",
        excel_none="Không dùng bảng ghi",
        template="Mẫu PPT",
        output="Tệp đầu ra",
        more="Cài đặt thêm",
        less="Ẩn cài đặt",
        start="Tạo báo cáo",
        open_out="Mở thư mục đầu ra",
        help="Hướng dẫn",
        reset="Khôi phục mặc định",
        ready="Sẵn sàng: chọn thư mục ảnh rồi bấm Tạo báo cáo",
        scanning="Đang quét ảnh…",
        scan_done="Tìm thấy {sns} SN · {photos} ảnh",
        scan_none="Không có ảnh dùng được trong thư mục này",
        need_photo="Vui lòng chọn thư mục ảnh",
        missing_photo="Không tìm thấy thư mục ảnh:\n{path}",
        running="Đang tạo…",
        done="Xong: {pages} trang · {photos} ảnh · {sns} SN",
        failed="Lỗi: {msg}",
        log_title="Nhật ký",
        help_title="Hướng dẫn",
        auto="Giá trị mặc định đã sẵn sàng — chỉ cần bấm Tạo báo cáo",
    ),
}

# 运行期补充词条（停止 / 打开报告）
UI_T["zh"].update({
    "cancel": "停止",
    "cancelled": "已取消生成，可修改设置后重试。",
    "open_report": "打开报告",
    "err_template": "模板不存在：{path}",
    "loaded": "已读取 {n} 个 SN",
    "log_excel_label": "记录表",
    "log_output_label": "输出",
    "partial": "{n} 张图片未能加入，已跳过",
    "match_stats": "记录表匹配：{matched} 个 SN，未匹配 {missed} 个",
    "grid_result": "{c} × {r} = {p} 张/页",
})
UI_T["en"].update({
    "cancel": "Stop",
    "cancelled": "Generation cancelled. Adjust settings and try again.",
    "open_report": "Open report",
    "err_template": "Template not found: {path}",
    "loaded": "{n} SNs loaded",
    "log_excel_label": "Record sheet",
    "log_output_label": "Output",
    "partial": "{n} images could not be added and were skipped",
    "match_stats": "Record sheet: {matched} SNs matched, {missed} not matched",
    "grid_result": "{c} × {r} = {p} photos",
})
UI_T["vi"].update({
    "cancel": "Dừng",
    "cancelled": "Đã hủy tạo báo cáo. Hãy chỉnh cài đặt rồi thử lại.",
    "open_report": "Mở báo cáo",
    "err_template": "Không tìm thấy mẫu: {path}",
    "loaded": "Đã đọc {n} SN",
    "log_excel_label": "Bảng ghi",
    "log_output_label": "Đầu ra",
    "partial": "{n} ảnh không thêm được, đã bỏ qua",
    "match_stats": "Bảng ghi: khớp {matched} SN, không khớp {missed}",
    "grid_result": "{c} × {r} = {p} ảnh",
})


GROUP_ORDER = ["single", "sn", "project", "customer", "date", "batch"]
UI_T["zh"].update({
    "grp_source": "① 选择照片文件夹与输出",
    "grp_settings": "② 报告设置",
    "group_label": "输出方式",
    "group_single": "合并为一个 PPT（推荐）",
    "group_sn": "每个 SN 一份",
    "group_project": "每个测试项目一份",
    "group_customer": "每个客户一份",
    "group_date": "每个日期一份",
    "group_batch": "每个批次一份",
    "opt_issues": "数据体检页（有问题时）",
    "open_report": "打开报告",
    "view_issues": "查看问题清单",
    "preflight": "预检",
    "template_cfg": "模板配置…",
    "issues_title": "数据预检 / 问题清单",
    "issues_found": "预检：{e} 个错误，{w} 个警告",
    "issues_none": "未发现问题。",
    "relocate_output": "输出文件正被其他程序占用。是否重新选择输出路径？",
    "preflight_running": "正在预检…",
    "preflight_done": "预检完成：{e} 个错误，{w} 个警告",
    "retry": "重试失败项",
    "retry_none": "没有需要重试的失败项",
    "retry_log": "重试失败项（重新生成，未变化照片走缓存）",
    "issues_file": "问题清单：{path}",
    "tpl_title": "模板与样式配置",
    "tpl_current": "当前模板：{path}",
    "tpl_import": "导入 PPT 模板…",
    "tpl_check": "检查模板",
    "tpl_save": "保存",
    "tpl_close": "关闭",
    "tpl_imported": "已选择模板：{name}",
    "tpl_ok": "模板与样式检查通过。",
    "tpl_errors": "发现 {n} 个错误，请修正后再保存。",
    "tpl_saved": "模板配置已保存。",
    "tpl_browse": "浏览…",
    "issue_error": "错误",
    "issue_warn": "警告",
})
UI_T["en"].update({
    "grp_source": "1. Photo folder & output",
    "grp_settings": "2. Report settings",
    "group_label": "Output",
    "group_single": "One merged PPT (recommended)",
    "group_sn": "One PPT per SN",
    "group_project": "One PPT per test project",
    "group_customer": "One PPT per customer",
    "group_date": "One PPT per date",
    "group_batch": "One PPT per batch",
    "opt_issues": "Data check page (if issues)",
    "open_report": "Open report",
    "view_issues": "View issue list",
    "preflight": "Preflight",
    "template_cfg": "Template setup…",
    "issues_title": "Preflight / Issue list",
    "issues_found": "Preflight: {e} errors, {w} warnings",
    "issues_none": "No issues found.",
    "relocate_output": "The output file is locked by another program. Choose another output path?",
    "preflight_running": "Running preflight…",
    "preflight_done": "Preflight done: {e} errors, {w} warnings",
    "retry": "Retry failed",
    "retry_none": "Nothing to retry",
    "retry_log": "Retrying failed items (unchanged photos use cache)",
    "issues_file": "Issue list: {path}",
    "tpl_title": "Template & style setup",
    "tpl_current": "Current template: {path}",
    "tpl_import": "Import PPT template…",
    "tpl_check": "Check template",
    "tpl_save": "Save",
    "tpl_close": "Close",
    "tpl_imported": "Template selected: {name}",
    "tpl_ok": "Template and style checks passed.",
    "tpl_errors": "{n} error(s) found; fix before saving.",
    "tpl_saved": "Template setup saved.",
    "tpl_browse": "Browse…",
    "issue_error": "Error",
    "issue_warn": "Warning",
})
UI_T["vi"].update({
    "grp_source": "1. Thư mục ảnh và đầu ra",
    "grp_settings": "2. Cài đặt báo cáo",
    "group_label": "Đầu ra",
    "group_single": "Gộp một PPT (khuyến nghị)",
    "group_sn": "Mỗi SN một PPT",
    "group_project": "Mỗi dự án một PPT",
    "group_customer": "Mỗi khách hàng một PPT",
    "group_date": "Mỗi ngày một PPT",
    "group_batch": "Mỗi lô một PPT",
    "opt_issues": "Trang kiểm tra dữ liệu (nếu có)",
    "open_report": "Mở báo cáo",
    "view_issues": "Xem danh sách vấn đề",
    "preflight": "Kiểm tra trước",
    "template_cfg": "Cấu hình mẫu…",
    "issues_title": "Kiểm tra trước / Vấn đề",
    "issues_found": "Kiểm tra trước: {e} lỗi, {w} cảnh báo",
    "issues_none": "Không có vấn đề.",
    "relocate_output": "Tệp đầu ra đang bị chương trình khác chiếm dụng. Chọn đường dẫn đầu ra khác?",
    "preflight_running": "Đang kiểm tra trước…",
    "preflight_done": "Kiểm tra xong: {e} lỗi, {w} cảnh báo",
    "retry": "Thử lại mục lỗi",
    "retry_none": "Không có mục cần thử lại",
    "retry_log": "Thử lại mục lỗi (ảnh không đổi dùng bộ đệm)",
    "issues_file": "Danh sách vấn đề: {path}",
    "tpl_title": "Cấu hình mẫu & kiểu",
    "tpl_current": "Mẫu hiện tại: {path}",
    "tpl_import": "Nhập mẫu PPT…",
    "tpl_check": "Kiểm tra mẫu",
    "tpl_save": "Lưu",
    "tpl_close": "Đóng",
    "tpl_imported": "Đã chọn mẫu: {name}",
    "tpl_ok": "Kiểm tra mẫu và kiểu đạt.",
    "tpl_errors": "Có {n} lỗi; sửa trước khi lưu.",
    "tpl_saved": "Đã lưu cấu hình mẫu.",
    "tpl_browse": "Chọn…",
    "issue_error": "Lỗi",
    "issue_warn": "Cảnh báo",
})
TPL_LABELS = {
    "zh": {k: v for k, v in tplmod.STYLE_FIELDS},
    "en": {"cover_title": "Cover title", "cover_subtitle": "Cover subtitle",
           "header_text": "Header text", "footer_text": "Footer text",
           "logo_path": "Logo", "font_name": "Latin font", "font_name_cjk": "CJK font",
           "title_font": "Title size", "caption_font": "Caption size",
           "accent_color": "Accent color", "text_color": "Text color",
           "muted_color": "Muted color", "photos_per_page": "Photos per page"},
    "vi": {"cover_title": "Tiêu đề bìa", "cover_subtitle": "Phụ đề bìa",
           "header_text": "Văn bản đầu trang", "footer_text": "Văn bản chân trang",
           "logo_path": "Logo", "font_name": "Phông chữ Latin",
           "font_name_cjk": "Phông chữ CJK", "title_font": "Cỡ tiêu đề",
           "caption_font": "Cỡ chú thích", "accent_color": "Màu nhấn",
           "text_color": "Màu chữ", "muted_color": "Màu chữ phụ",
           "photos_per_page": "Ảnh mỗi trang"},
}

HELP = {
    "zh": """拆机报告生成器 v{ver}

一、最快用法
1) 点「浏览…」选择照片文件夹（只要里面按 SN 分好了子文件夹）；
2) 直接点「生成报告」。封面、SN 清单、SN 明细、拆机记录、BOM、照片页会自动排版。

二、照片目录结构（三种都支持）
  型号 / 测试项目 / SN码 / 照片        ← 推荐，可自动带出型号与项目
  型号 / SN码 / 照片
  SN码 / 照片
照片格式：jpg / jpeg / png / bmp / gif / tif / tiff / webp / heic（HEIC 自动转换）。

三、记录表（可选）
用「模板\拆机报告记录模板.xlsx」，包含三张表：
  SN_List          每个 SN 一行：型号、项目、P/N、批次、阶段、日期、测试人、结论、客户、报告编号、问题
  Teardown_Record  拆机步骤：SN、项目、细节、备注
  BOM              物料：SN、位号、描述、料号、厂商、数量、备注
表头可以是中文、英文或越南文；匹配不到的 SN 不报错，只是不带记录表信息。

四、页面顺序
封面 → SN 清单 → （每个 SN）明细 → 拆机记录 → BOM → 照片页。
封面和明细页只显示实际读到的字段；BOM 页没有数据就不会生成。

五、照片排版
自动：每页上限 6 / 9 / 12 / 16（默认 12），程序按实际张数选格子并均分页数，
例如 13 张拆成 7 + 6，25 张拆成 9 + 8 + 8。
手动：自己填「列 × 行」，每页张数 = 列 × 行（如 4 × 3 = 12），照片按该网格
铺满，最后一页留空也不拉伸。

六、报告编号规则
默认 TR-{yyyymmdd}-{seq:03d}，可用占位符：
  {date} 日期  {yyyymmdd} 20261208  {yyyymm}  {yy}  {project}  {model}
  {customer}  {sn}  {seq}  {seq:03d}  {seq:02d}
在「报告信息」里改规则与起始序号即可。

七、语言
界面：中文 / English / Tiếng Việt（右上角切换）。
报告：英文 / 中文 / 越南文，与界面语言相互独立。

八、常见问题
· 生成很慢：第一次会解码并压缩大图，属正常；照片多时建议保留「压缩大图」。
· 中文报告字体不对：模板与系统中需有「Microsoft YaHei」。
· 输出被占用：先关闭正在打开的 PPT 再生成。
· 想换模板：替换同目录的 背景.pptx，或在「更多设置」里另选。
""",
    "en": """Teardown Report Generator v{ver}

1) Quick start
Pick the photo folder, then press "Generate report". Cover, SN list, SN details,
teardown record, BOM and photo pages are laid out automatically.

2) Folder layouts (all supported)
  model / project / SN / photos   (recommended)
  model / SN / photos
  SN / photos
Image types: jpg, jpeg, png, bmp, gif, tif, tiff, webp, heic (HEIC auto-converted).

3) Record sheet (optional)
Use "模板\拆机报告记录模板.xlsx" with three sheets:
  SN_List          one row per SN: model, project, P/N, batch, stage, date, tester, result, customer, report no., issue
  Teardown_Record  steps: SN, item, detail, remark
  BOM              parts: SN, refdes, description, part number, manufacturer, qty, remark
Headers may be Chinese, English or Vietnamese; unmatched SNs are simply left blank.

4) Page order
Cover, SN list, per-SN detail, teardown record, BOM, photo pages.
Only filled fields are printed; the BOM page is skipped when there is no data.

5) Photo layout
Auto: photos per page 6 / 9 / 12 / 16 (default 12); pages are balanced, e.g. 13 -> 7+6.
Fixed: set columns x rows yourself (e.g. 4 x 3 = 12 per page); photos follow that
grid and the last page keeps empty slots.

6) Report number rule
Default TR-{yyyymmdd}-{seq:03d}; placeholders: {date} {yyyymmdd} {yyyymm} {yy}
{project} {model} {customer} {sn} {seq} {seq:03d} {seq:02d}.

7) Languages
UI: 中文 / English / Tiếng Việt (top right). Report language is chosen separately.

8) FAQ
- Slow first run is normal: photos are decoded and compressed.
- Chinese report text needs Microsoft YaHei installed.
- Close the PPT in PowerPoint before regenerating.
""",
    "vi": """Trình tạo báo cáo tháo máy v{ver}

1) Bắt đầu nhanh
Chọn thư mục ảnh rồi bấm "Tạo báo cáo". Trang bìa, danh sách SN, chi tiết SN,
biên bản tháo, BOM và các trang ảnh được tạo tự động.

2) Cấu trúc thư mục (đều hỗ trợ)
  model / dự án / SN / ảnh   (khuyến nghị)
  model / SN / ảnh
  SN / ảnh
Định dạng: jpg, jpeg, png, bmp, gif, tif, tiff, webp, heic (HEIC tự chuyển đổi).

3) Bảng ghi (tùy chọn)
Dùng "模板\拆机报告记录模板.xlsx" gồm 3 sheet: SN_List, Teardown_Record, BOM.
Tiêu đề có thể là tiếng Trung, Anh hoặc Việt; SN không khớp sẽ được bỏ qua.

4) Thứ tự trang
Bìa, danh sách SN, chi tiết từng SN, biên bản tháo, BOM, các trang ảnh.

5) Bố cục ảnh
Tự động: tối đa 6/9/12/16 ảnh mỗi trang (mặc định 12), chia đều, ví dụ 13 -> 7+6.
Thủ công: tự nhập cột x hàng (ví dụ 4 x 3 = 12 ảnh/trang); ảnh xếp theo lưới,
trang cuối giữ ô trống.

6) Quy tắc số báo cáo
Mặc định TR-{yyyymmdd}-{seq:03d}; biến: {date} {yyyymmdd} {yyyymm}
{project} {model} {customer} {sn} {seq} {seq:03d} {seq:02d}.

7) Ngôn ngữ
Giao diện: 中文 / English / Tiếng Việt. Ngôn ngữ báo cáo chọn riêng.

8) Câu hỏi thường gặp
- Lần đầu chạy chậm do phải giải mã và nén ảnh.
- Báo cáo tiếng Trung cần font Microsoft YaHei.
- Đóng PPT đang mở trước khi tạo lại.
""",
}


_HELP_EXTRA = {
    "zh": """
九、V1.4 新增
· 输出方式可选：合并一个 PPT、每个 SN / 测试项目 / 客户 / 日期 / 批次 一份；
  分份输出时在输出文件旁的“同名文件夹”里生成，重名自动加 _2。
· 「预检」会在生成前检查坏图、HEIC 不支持、重复 SN、空目录、记录表字段与输出占用，
  问题清单窗口逐条列出照片 / SN / Excel 行号；问题清单也会写成 <输出名>_issues.txt。
· 生成中单张照片失败会跳过并记入失败项；完成后可点「重试失败项」。
· 照片压缩结果有磁盘缓存，未变化的照片再次生成会直接复用。
· 输出文件被 PowerPoint 占用时会提示，并在第①步重新选择输出文件即可。
· 「模板配置…」可导入 PPT 模板并设置封面标题/副标题、页眉、页脚、Logo、字体、
  配色和每页照片数，并即时检查；设置自动保存，下次打开继续生效。
· 生成按钮始终是「生成报告」，完成后点独立的「打开报告」查看结果。
""",
    "en": """
9) V1.4 additions
- Output can be one merged PPT or one PPT per SN / test project / customer / date / batch.
  Grouped outputs go into a same-named folder next to the output path (duplicates get _2).
- Preflight checks bad images, unsupported HEIC, duplicate SNs, empty folders, record-sheet
  columns and output locks; the issue list shows each photo / SN / Excel row and is also
  written to <output>_issues.txt.
- A failed photo is skipped and listed; use Retry failed to regenerate after fixing it.
- Prepared photos are cached on disk, so unchanged photos are reused.
- If the output is open in PowerPoint you get a clear message; choose another output file.
- Template setup imports a PPT template and edits cover title/subtitle, header, footer,
  logo, fonts, colors and photos per page, with live checks; settings save automatically.
- Generate stays on the button after completion; use the separate Open report button.
""",
    "vi": """
9) V1.4 bổ sung
- Có thể xuất một PPT gộp hoặc mỗi SN / dự án / khách hàng / ngày / lô một PPT;
  khi tách nhóm sẽ tạo thư mục cùng tên cạnh tệp đầu ra (trùng tên thêm _2).
- Kiểm tra trước sẽ báo ảnh lỗi, HEIC không hỗ trợ, SN trùng, thư mục trống, cột bảng ghi
  và tệp đầu ra bị khóa; danh sách hiển thị từng ảnh / SN / dòng Excel.
- Ảnh lỗi khi tạo sẽ được bỏ qua và ghi lại; dùng Thử lại mục lỗi sau khi sửa.
- Ảnh đã nén được lưu đệm trên đĩa nên lần sau tạo lại sẽ dùng lại.
- Tệp đầu ra đang mở trong PowerPoint sẽ có thông báo rõ; chọn tệp khác ở bước 1.
- Cấu hình mẫu cho phép nhập PPT, sửa tiêu đề bìa, đầu/chân trang, logo, phông, màu
  và số ảnh mỗi trang, có kiểm tra; cài đặt tự động lưu.
- Nút Tạo báo cáo luôn giữ nguyên; sau khi xong bấm nút Mở báo cáo riêng.
""",
}
for _k in list(HELP):
    HELP[_k] = HELP[_k] + _HELP_EXTRA.get(_k, "")

def resource_path(*parts) -> Path:
    for base in (bundled_dir(), app_dir(), Path(__file__).resolve().parent):
        p = base.joinpath(*parts)
        if p.exists():
            return p
    return app_dir().joinpath(*parts)


def is_writable(path: Path) -> bool:
    try:
        path.mkdir(parents=True, exist_ok=True)
        probe = path / ".write_test"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink()
        return True
    except Exception:
        return False


def default_output() -> Path:
    target = app_dir() / "Tear_down_record_output.pptx"
    if is_writable(app_dir()):
        return target
    desk = Path.home() / "Desktop"
    if desk.is_dir() and is_writable(desk):
        return desk / "Tear_down_record_output.pptx"
    return Path.cwd() / "Tear_down_record_output.pptx"


def find_photo_dir() -> str:
    cands = [app_dir() / "photo", app_dir() / "照片", Path.cwd() / "photo", Path.cwd() / "照片"]
    for c in cands:
        if c.is_dir():
            try:
                for sub in c.iterdir():
                    if sub.is_dir():
                        return str(c)
            except OSError:
                pass
    return ""


def find_record_sheet(photo_dir: str) -> str:
    bases = []
    if photo_dir:
        bases.append(Path(photo_dir).parent)
        bases.append(Path(photo_dir))
    bases.append(app_dir())
    for base in bases:
        try:
            files = list(base.glob("*.xlsx")) + list(base.glob("*.xlsm")) + list(base.glob("*.csv"))
        except OSError:
            continue
        for f in files:
            low = f.name.lower()
            if "~$" in low:
                continue
            if any(k in low for k in ("record", "记录", "teardown", "bom", "report")):
                return str(f)
    return ""


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="TeardownReport",
        description="Build a teardown report PPT from photo folders (with an optional record sheet).")
    p.add_argument("-i", "--input", help="photo root folder")
    p.add_argument("-o", "--output", help="output .pptx (a folder when one PPT per SN)")
    p.add_argument("-t", "--template", help="PPT template (default: 背景.pptx next to the app)")
    p.add_argument("-x", "--excel", help="record sheet .xlsx/.xlsm/.csv (optional)")
    p.add_argument("-c", "--config", help="配置文件路径")
    p.add_argument("--mode", choices=["single", "per-sn"], default=None,
                   help="兼容写法：single 或 per-sn（等同 --group-by sn）")
    p.add_argument("--group-by", choices=["single", "sn", "project", "customer", "date", "batch"],
                   default=None, help="输出分组方式")
    p.add_argument("--dry-run", action="store_true", help="只预检，不生成报告")
    p.add_argument("--json", action="store_true", help="以 JSON 输出结果（便于自动化）")
    p.add_argument("--json-out", default=None, help="把 JSON 结果写入指定文件")
    p.add_argument("--report-lang", choices=["en", "zh", "vi"], default=None)
    p.add_argument("--per-page", type=int, default=None)
    p.add_argument("--layout", choices=["auto", "fixed"], default=None,
                   help="照片排版：auto 自动 / fixed 固定网格")
    p.add_argument("--grid", default=None, help="手动网格，如 4x3（配合 --layout fixed）")
    p.add_argument("--customer", default=None)
    p.add_argument("--tester", default=None)
    p.add_argument("--report-rule", default=None)
    p.add_argument("--seq-start", type=int, default=None)
    p.add_argument("--no-cover", action="store_true")
    p.add_argument("--no-summary", action="store_true")
    p.add_argument("--no-info", action="store_true")
    p.add_argument("--no-bom", action="store_true")
    p.add_argument("--no-notes", action="store_true")
    p.add_argument("--no-caption", action="store_true")
    p.add_argument("--no-compress", action="store_true")
    p.add_argument("--max-px", type=int, default=None)
    p.add_argument("--open", action="store_true")
    p.add_argument("--cli", action="store_true")
    p.add_argument("-v", "--verbose", action="store_true")
    p.add_argument("--version", action="version", version="%(prog)s " + VERSION)
    return p


def _cli_payload(args, payload):
    text = json.dumps(payload, ensure_ascii=False, indent=2)
    if getattr(args, "json", False):
        print(text)
    if getattr(args, "json_out", None):
        try:
            out = Path(args.json_out)
            out.parent.mkdir(parents=True, exist_ok=True)
            out.write_text(text, encoding="utf-8")
        except OSError as exc:
            print("ERROR: cannot write --json-out: %s" % exc)
    return int(payload.get("exit_code", 0))


def _cli_fail(args, message, code, issues=None):
    if not getattr(args, "json", False):
        print("ERROR: %s" % message)
    payload = {"ok": False, "exit_code": code, "error": message, "dry_run": bool(getattr(args, "dry_run", False))}
    if issues is not None:
        payload["issues"] = issues
    return _cli_payload(args, payload)


def run_cli(args) -> int:
    cfg = load_config(args.config)
    lang = cfg.get("ui_lang", "zh")
    if args.report_lang:
        cfg["report_lang"] = args.report_lang
    if args.group_by:
        group = args.group_by
    elif args.mode == "per-sn":
        group = "sn"
    elif args.mode == "single":
        group = "single"
    else:
        group = cfg.get("group_by") or ("sn" if cfg.get("mode") == "per_sn" else "single")
    cfg["group_by"] = pipeline.normalize_group_by(group)
    cfg["mode"] = "per_sn" if cfg["group_by"] == "sn" else "single"
    if args.per_page:
        cfg["photos_per_page"] = args.per_page
    if args.layout:
        cfg["layout_mode"] = args.layout
    if args.grid:
        try:
            gc, gr = str(args.grid).lower().split("x")
            cfg["grid_cols"] = max(1, min(10, int(gc)))
            cfg["grid_rows"] = max(1, min(8, int(gr)))
            cfg["layout_mode"] = "fixed"
        except Exception:
            return _cli_fail(args, "--grid expects COLxROW, e.g. 4x3", 2)
    cfg["include_cover"] = not args.no_cover
    cfg["include_summary"] = not args.no_summary
    cfg["include_info"] = not args.no_info
    cfg["include_bom"] = not args.no_bom
    cfg["include_notes"] = not args.no_notes
    cfg["show_caption"] = not args.no_caption
    cfg["compress"] = not args.no_compress
    cfg["open_after"] = args.open
    if args.max_px:
        cfg["max_px"] = args.max_px
    if args.customer is not None:
        cfg["customer"] = args.customer
    if args.tester is not None:
        cfg["tester"] = args.tester
    if args.report_rule:
        cfg["report_rule"] = args.report_rule
    if args.seq_start is not None:
        cfg["seq_start"] = args.seq_start
    template = args.template or str(find_template(cfg.get("template", "背景.pptx")))
    if not template or not Path(template).exists():
        return _cli_fail(args, "template not found: %s" % template, 2)
    cfg["_template_path"] = str(template)
    out = args.output or str(default_output())
    if not Path(out).suffix:
        out += ".pptx"
    photo = args.input or find_photo_dir()
    if not photo or not Path(photo).is_dir():
        return _cli_fail(args, "photo folder not found; pass -i <folder>", 2)
    excel = args.excel if args.excel is not None else find_record_sheet(photo)

    def progress(msg, pct=None):
        if not args.json:
            print("  %s" % msg)

    try:
        issues = []
        data = pipeline.load_records(photo, excel, cfg, issues=issues)
        records = data.get("records", [])
        report = health.assess(
            issues, records, data.get("book"), data.get("stats") or {},
            photo_root=photo, excel_path=excel, cfg=cfg,
            template_path=template, out_path=out)
        issues = report.get("issues") or []
        lang = cfg.get("ui_lang", "zh")
        issue_items = [{"code": i.get("code"), "severity": i.get("severity"),
                        "message": health.issue_text(lang, i)} for i in issues]
        issues_path = ""
        if issues:
            issues_path = health.write_issue_report(
                health.issues_filename(out), issues, lang)
        payload = {
            "ok": not bool(report.get("fatal")),
            "dry_run": bool(args.dry_run),
            "records": len(records),
            "errors": report.get("errors", 0),
            "warnings": report.get("warnings", 0),
            "issues": issue_items,
            "issues_file": issues_path,
            "group_by": cfg["group_by"],
            "output": out,
        }
        if report.get("fatal"):
            locked = any(i.get("code") in ("output_locked", "output_dir")
                         and i.get("severity") == "error" for i in issues)
            code = 4 if locked else (3 if not records else 2)
            if not args.json:
                print("PREFLIGHT: %d record(s), %d error(s), %d warning(s)"
                      % (len(records), report.get("errors", 0), report.get("warnings", 0)))
                for it in issue_items:
                    print("  [%s] %s" % (it["severity"], it["message"]))
            payload["exit_code"] = code
            payload["error"] = "; ".join(it["message"] for it in issue_items
                                         if it["severity"] == "error") or "preflight failed"
            return _cli_payload(args, payload)
        if args.dry_run:
            if not args.json:
                print("PREFLIGHT: %d record(s), %d error(s), %d warning(s)"
                      % (len(records), report.get("errors", 0), report.get("warnings", 0)))
                for it in issue_items:
                    print("  [%s] %s" % (it["severity"], it["message"]))
                print("DRY-RUN: no report generated")
            payload["exit_code"] = 0
            return _cli_payload(args, payload)
        if not records:
            return _cli_fail(args, "no usable photos found", 3)
        results = pipeline.generate(records, cfg, out, progress=progress, issues=issues)
        summary = pipeline.summarize(records, results)
        payload.update({
            "ok": True, "exit_code": 0,
            "pages": summary["pages"], "photos": summary["photos"], "sns": summary["sns"],
            "files": summary["files"], "failed_photos": summary.get("failures", []),
        })
        if not args.json:
            print("DONE: %d pages / %d photos / %d SNs"
                  % (summary["pages"], summary["photos"], summary["sns"]))
            for item in results:
                print("   File:", item.get("file"))
            if issues:
                print("   WARN: %d issue(s); see %s" % (len(issues), issues_path))
            if summary.get("failures"):
                print("   WARN: %d images skipped" % len(summary["failures"]))
        return _cli_payload(args, payload)
    except pipeline.OutputLockedError as exc:
        if args.verbose:
            traceback.print_exc()
        return _cli_fail(args, str(exc), 4)
    except Exception as exc:
        if args.verbose:
            traceback.print_exc()
        return _cli_fail(args, str(exc), 1)

REPORT_LANG_CHOICES = [("en", "English"), ("zh", "中文"), ("vi", "Tiếng Việt")]


class App:
    """主界面。"""

    def __init__(self, root: tk.Tk, config_path=None):
        self.root = root
        self.config_file = config_path or user_config_path()
        try:
            self.cfg = load_config(self.config_file)
        except Exception:
            self.cfg = load_config(None)
        self.lang = normalize_lang(self.cfg.get("ui_lang", "zh"))
        if self.lang not in UI_T:
            self.lang = "zh"
        self.font_family = "Microsoft YaHei UI" if self.lang == "zh" else "Segoe UI"
        self.queue = queue.Queue()
        self.results = []
        self.running = False
        self._scan_job = None
        self._log_lines = []
        self._advanced_open = False
        self._status_pct = 0
        self.cancel_evt = threading.Event()
        self._done_state = False
        self._last_file = ""

        self.root.title("%s v%s" % (APP_TITLE, VERSION))
        try:
            sh = self.root.winfo_screenheight()
        except Exception:
            sh = 900
        win_h = max(720, min(1000, sh - 80))
        self.root.geometry("1000x%d" % win_h)
        geo = str(self.cfg.get("win_geometry") or "")
        try:
            size, x, y = geo.split("+")[0], int(geo.split("+")[1]), int(geo.split("+")[2])
            w, h = (int(v) for v in size.split("x"))
            sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
            if 700 <= w <= sw and 600 <= h <= sh:
                x = max(0, min(x, sw - w - 20))
                y = max(0, min(y, sh - h - 60))
                self.root.geometry("%dx%d+%d+%d" % (w, h, x, y))
        except Exception:
            pass
        self.root.minsize(900, 720)
        self.root.configure(bg=BG)
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

        self._init_vars()
        self.var_photo.trace_add("write", self._on_photo_var)
        self._init_style()
        self._set_icon()
        self._build()
        self._bind_autosave()
        self.root.bind("<Control-Return>", lambda e: self.start())
        self.root.bind("<F5>", lambda e: self._primary())
        self.root.bind("<Escape>", lambda e: self._cancel())
        self.root.bind("<F1>", lambda e: self.show_help())
        self.root.after(120, self._poll)
        self.root.after(260, self._auto_defaults)

    # ---------------- 基础 ----------------
    def tr(self, key, **kw):
        text = UI_T.get(self.lang, UI_T["zh"]).get(key, key)
        if kw:
            try:
                return text.format(**kw)
            except Exception:
                return text
        return text

    def _init_vars(self):
        c = self.cfg
        self.var_photo = tk.StringVar(value=c.get("last_photo") or c.get("_last_photo", "") or "")
        saved_tpl = c.get("template_path") or c.get("_template_path", "") or ""
        if not saved_tpl or not Path(saved_tpl).exists():
            saved_tpl = str(find_template(c.get("template", "背景.pptx")))
        self.var_template = tk.StringVar(value=saved_tpl)
        self.var_output = tk.StringVar(value=c.get("last_output") or c.get("_last_output", "") or "")
        self.var_excel = tk.StringVar(value=c.get("last_excel") or c.get("_last_excel", "") or "")
        old_group = c.get("group_by") or ("sn" if c.get("mode") == "per_sn" else "single")
        try:
            group = pipeline.normalize_group_by(old_group)
        except Exception:
            group = "single"
        if group not in GROUP_ORDER:
            group = "single"
        self.var_group = tk.StringVar(value=group)
        self.var_group_label = tk.StringVar(value="")
        self.var_mode = tk.StringVar(value="per_sn" if group == "sn" else "single")
        self.var_report_lang = tk.StringVar(value=normalize_lang(c.get("report_lang", "en")))
        self.var_per_page = tk.StringVar(value=str(c.get("photos_per_page", 12)))
        self.var_layout_mode = tk.StringVar(value=str(c.get("layout_mode", "auto")))
        self.var_cols = tk.StringVar(value=str(c.get("grid_cols", 4)))
        self.var_rows = tk.StringVar(value=str(c.get("grid_rows", 3)))
        self.var_cover = tk.BooleanVar(value=bool(c.get("include_cover", True)))
        self.var_summary = tk.BooleanVar(value=bool(c.get("include_summary", True)))
        self.var_info = tk.BooleanVar(value=bool(c.get("include_info", True)))
        self.var_bom = tk.BooleanVar(value=bool(c.get("include_bom", True)))
        self.var_caption = tk.BooleanVar(value=bool(c.get("show_caption", True)))
        self.var_compress = tk.BooleanVar(value=bool(c.get("compress", True)))
        self.var_open = tk.BooleanVar(value=bool(c.get("open_after", False)))
        self.var_issues = tk.BooleanVar(value=bool(c.get("include_issues", False)))
        self.var_customer = tk.StringVar(value=c.get("customer", "") or "")
        self.var_tester = tk.StringVar(value=c.get("tester", "") or "")
        self.var_rule = tk.StringVar(value=c.get("report_rule", "TR-{yyyymmdd}-{seq:03d}"))
        self.var_seq = tk.StringVar(value=str(c.get("seq_start", 1)))
        self.var_status = tk.StringVar(value="")
        self.var_scan = tk.StringVar(value="")
        self._lang_index = LANG_INDEX.get(self.lang, 0)
        self._save_job = None
        self._traces_bound = False
        self._last_issues_path = ""
        self._last_summary = {}
        self._last_report = {}
        self._retry_state = None
        self.var_status.set(self.tr("ready"))

    def _init_style(self):
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure(".", font=(self.font_family, 10))
        style.configure("TEntry", padding=4)
        style.configure("TCombobox", padding=4)
        style.configure("TCheckbutton", background="white", font=(self.font_family, 10))
        style.configure("TRadiobutton", background="white", font=(self.font_family, 10))
        style.configure("Accent.TButton", font=(self.font_family, 11, "bold"))
        style.configure("Action.TButton", font=(self.font_family, 9), padding=(4, 2))
        style.configure(
            "Blue.Horizontal.TProgressbar",
            troughcolor="#E6EBF5", background=ACCENT, thickness=8, borderwidth=0,
        )

    def _set_icon(self):
        png = resource_path("assets", "icon.png")
        try:
            self._icon_img = tk.PhotoImage(file=str(png))
            self.root.iconphoto(True, self._icon_img)
        except Exception:
            self._icon_img = None
            self._icon_small = None
            return
        try:
            factor = max(1, int(round(self._icon_img.width() / 44.0)))
            self._icon_small = self._icon_img.subsample(factor, factor)
            self._header_icon = tk.PhotoImage(file=str(png))
            self._header_icon = self._header_icon.subsample(
                max(1, int(round(self._header_icon.width() / 44.0))),
                max(1, int(round(self._header_icon.height() / 44.0))),
            )
        except Exception:
            self._icon_small = None

    def _card(self, parent, title=None, pad=12):
        outer = tk.Frame(parent, bg="white", highlightthickness=1,
                         highlightbackground="#E1E6F0")
        outer.pack(fill="x", pady=(0, 8))
        inner = tk.Frame(outer, bg="white")
        inner.pack(fill="both", expand=True, padx=pad, pady=(pad - 3, pad - 3))
        if title:
            trow = tk.Frame(inner, bg="white")
            trow.pack(fill="x", pady=(0, 10))
            tk.Frame(trow, bg=ACCENT, width=3, height=15).pack(side="left", padx=(0, 8))
            tk.Label(trow, text=title, bg="white", fg="#111827",
                     font=(self.font_family, 11, "bold"), anchor="w").pack(side="left")
        return inner

    def _check(self, parent, text, var):
        """经典 Checkbutton：clam 主题的 ttk 指示器会画成方框内 X，容易误读。"""
        return tk.Checkbutton(
            parent, text=text, variable=var, bg="white", fg="#1F2937",
            activebackground="white", activeforeground="#1F2937",
            selectcolor="white", bd=0, highlightthickness=0,
            font=(self.font_family, 10), cursor="hand2", anchor="w",
        )

    def _row(self, parent, label=None, width=14):
        row = tk.Frame(parent, bg="white")
        row.pack(fill="x", pady=3)
        if label:
            tk.Label(row, text=label, bg="white", fg="#4B5563", width=width,
                     anchor="w", font=(self.font_family, 10)).pack(side="left")
        return row

    # ---------------- 界面 ----------------
    def _build(self):
        for child in self.root.winfo_children():
            child.destroy()
        self.root.title("%s v%s" % (APP_TITLE, VERSION))
        self.root.configure(bg=BG)

        header = tk.Frame(self.root, bg="white")
        header.pack(fill="x")
        if getattr(self, "_header_icon", None) is not None:
            tk.Label(header, image=self._header_icon, bg="white").pack(
                side="left", padx=(18, 12), pady=12)
        text_box = tk.Frame(header, bg="white")
        text_box.pack(side="left", pady=(12, 10))
        title_row = tk.Frame(text_box, bg="white")
        title_row.pack(anchor="w")
        tk.Frame(title_row, bg=ACCENT, width=3, height=19).pack(
            side="left", padx=(0, 9), pady=(4, 0))
        tk.Label(title_row, text=APP_TITLE, bg="white", fg="#111827",
                 font=(self.font_family, 16, "bold"), anchor="w").pack(side="left")
        tk.Label(text_box, text=self.tr("subtitle"), bg="white", fg="#6B7280",
                 font=(self.font_family, 10), anchor="w").pack(anchor="w", pady=(4, 0))

        lang_box = tk.Frame(header, bg="white")
        lang_box.pack(side="right", padx=18)
        tk.Label(lang_box, text=self.tr("lang"), bg="white", fg="#6B7280",
                 font=(self.font_family, 9)).pack(anchor="e")
        self._lang_combo = ttk.Combobox(
            lang_box, state="readonly", width=12,
            values=[name for _, name in i18n.LANGS], font=(self.font_family, 10),
        )
        self._lang_combo.current(self._lang_index)
        self._lang_combo.pack(anchor="e", pady=(2, 0))
        self._lang_combo.bind("<<ComboboxSelected>>", self._on_lang_change)

        tk.Frame(self.root, bg="#DDE3EE", height=1).pack(fill="x")

        body = tk.Frame(self.root, bg=BG)
        body.pack(fill="both", expand=True, padx=16, pady=12)

        self.body = body
        self.bottom = tk.Frame(body, bg=BG)
        self.bottom.pack(side="bottom", fill="x")

        self.log_holder = tk.Frame(body, bg=BG)
        self.log_holder.pack(side="bottom", fill="both", expand=True, pady=(10, 0))

        wrap = tk.Frame(body, bg=BG)
        wrap.pack(side="top", fill="x")
        wrap.grid_rowconfigure(0, weight=1)
        wrap.grid_columnconfigure(0, weight=1)
        self.canvas = tk.Canvas(wrap, bg=BG, highlightthickness=0, bd=0, height=500)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        self.vbar = ttk.Scrollbar(wrap, orient="vertical", command=self.canvas.yview)
        self.vbar.grid(row=0, column=1, sticky="ns")
        self.canvas.configure(yscrollcommand=self.vbar.set)
        self.settings = tk.Frame(self.canvas, bg=BG)
        self._settings_item = self.canvas.create_window((0, 0), window=self.settings, anchor="nw")
        self._relayout_job = None
        self.settings.bind("<Configure>", lambda e: self._schedule_relayout())
        self.canvas.bind("<Configure>", self._on_canvas_configure)
        self.canvas.bind("<MouseWheel>", self._on_wheel)
        self.settings.bind("<MouseWheel>", self._on_wheel)
        body.bind("<Configure>", lambda e: self._schedule_relayout())
        self.root.bind("<Configure>", lambda e: self._schedule_relayout())

        # ① 照片文件夹
        card = self._card(self.settings, self.tr("grp_source"))
        row = tk.Frame(card, bg="white")
        row.pack(fill="x")
        tk.Label(row, text=self.tr("photo_label"), bg="white", fg="#4B5563",
                 font=(self.font_family, 10)).pack(side="left", padx=(0, 8))
        entry = ttk.Entry(row, textvariable=self.var_photo)
        entry.pack(side="left", fill="x", expand=True)
        ttk.Button(row, text=self.tr("browse"), command=self._browse_photo, width=9).pack(side="left", padx=(8, 0))
        tk.Label(card, text=self.tr("photo_hint"), bg="white", fg="#9CA3AF",
                 font=(self.font_family, 8), anchor="w").pack(fill="x", pady=(4, 0))
        self.lbl_scan = tk.Label(card, text="", bg="white", fg="#2E6BE6",
                                 font=(self.font_family, 9), anchor="w")
        self.lbl_scan.pack(fill="x", pady=(2, 0))

        row = tk.Frame(card, bg="white")
        row.pack(fill="x", pady=(6, 2))
        tk.Label(row, text=self.tr("output"), bg="white", fg="#4B5563", width=11,
                 anchor="w", font=(self.font_family, 10)).pack(side="left")
        ttk.Entry(row, textvariable=self.var_output).pack(side="left", fill="x", expand=True)
        ttk.Button(row, text=self.tr("browse"), width=9,
                   command=self._browse_output).pack(side="left", padx=(8, 0))

        # ② 报告设置
        card = self._card(self.settings, self.tr("grp_settings"))
        row = tk.Frame(card, bg="white")
        row.pack(fill="x", pady=(0, 6))
        tk.Label(row, text=self.tr("group_label"), bg="white", fg="#4B5563", width=11,
                 anchor="w", font=(self.font_family, 10)).pack(side="left")
        self._group_combo = ttk.Combobox(
            row, state="readonly", width=28,
            values=[self.tr("group_" + k) for k in GROUP_ORDER], font=(self.font_family, 10))
        try:
            self._group_combo.current(GROUP_ORDER.index(self.var_group.get()))
        except ValueError:
            self._group_combo.current(0)
        self._group_combo.pack(side="left")
        self._group_combo.bind("<<ComboboxSelected>>", self._on_group_change)
        self.var_group_label.set(self.tr("group_" + self.var_group.get()))

        row2 = tk.Frame(card, bg="white")
        row2.pack(fill="x", pady=(0, 6))
        tk.Label(row2, text=self.tr("report_lang"), bg="white", fg="#4B5563", width=11,
                 anchor="w", font=(self.font_family, 10)).pack(side="left")
        self._report_combo = ttk.Combobox(
            row2, state="readonly", width=14,
            values=[label for _, label in REPORT_LANG_CHOICES], font=(self.font_family, 10),
        )
        self._report_combo.current(self._report_lang_index())
        self._report_combo.pack(side="left", padx=(0, 24))
        self._report_combo.bind("<<ComboboxSelected>>", self._on_report_lang)

        tk.Label(row2, text=self.tr("per_page"), bg="white", fg="#4B5563",
                 font=(self.font_family, 10)).pack(side="left", padx=(0, 8))
        self._pp_combo = ttk.Combobox(row2, state="readonly", width=6,
                                      values=PER_PAGE_CHOICES, font=(self.font_family, 10))
        try:
            self._pp_combo.current(PER_PAGE_CHOICES.index(self.var_per_page.get()))
        except ValueError:
            self._pp_combo.current(2)
        self._pp_combo.pack(side="left")
        self._pp_combo.bind("<<ComboboxSelected>>", self._on_per_page)
        tk.Label(row2, text=self.tr("per_page_unit"), bg="white", fg="#6B7280",
                 font=(self.font_family, 9)).pack(side="left", padx=(6, 0))

        row3 = tk.Frame(card, bg="white")
        row3.pack(fill="x", pady=(0, 6))
        tk.Label(row3, text=self.tr("layout_label"), bg="white", fg="#4B5563", width=11,
                 anchor="w", font=(self.font_family, 10)).pack(side="left")
        ttk.Radiobutton(row3, text=self.tr("layout_auto"), value="auto",
                        variable=self.var_layout_mode,
                        command=self._on_layout_mode).pack(side="left", padx=(0, 16))
        ttk.Radiobutton(row3, text=self.tr("layout_fixed"), value="fixed",
                        variable=self.var_layout_mode,
                        command=self._on_layout_mode).pack(side="left", padx=(0, 16))
        self._sp_cols = ttk.Spinbox(row3, from_=1, to=10, width=3, textvariable=self.var_cols,
                                    command=self._on_grid_change)
        self._sp_cols.pack(side="left")
        self._sp_cols.bind("<FocusOut>", lambda e: self._on_grid_change())
        tk.Label(row3, text=" × ", bg="white", fg="#6B7280",
                 font=(self.font_family, 10)).pack(side="left")
        self._sp_rows = ttk.Spinbox(row3, from_=1, to=8, width=3, textvariable=self.var_rows,
                                    command=self._on_grid_change)
        self._sp_rows.pack(side="left")
        self._sp_rows.bind("<FocusOut>", lambda e: self._on_grid_change())
        self._lbl_grid = tk.Label(row3, text="", bg="white", fg="#6B7280",
                                  font=(self.font_family, 9))
        self._lbl_grid.pack(side="left", padx=(10, 0))
        self.var_cols.trace_add("write", lambda *a: self._on_grid_change())
        self.var_rows.trace_add("write", lambda *a: self._on_grid_change())

        opts = tk.Frame(card, bg="white")
        opts.pack(fill="x", pady=(2, 0))
        pairs = [
            (self.tr("opt_cover"), self.var_cover),
            (self.tr("opt_summary"), self.var_summary),
            (self.tr("opt_info"), self.var_info),
            (self.tr("opt_bom"), self.var_bom),
            (self.tr("opt_caption"), self.var_caption),
            (self.tr("opt_compress"), self.var_compress),
            (self.tr("opt_issues"), self.var_issues),
        ]
        for i, (text, var) in enumerate(pairs):
            self._check(opts, text, var).grid(
                row=i // 3, column=i % 3, sticky="w", padx=(0, 24), pady=4)

        # 高级设置
        adv_bar = tk.Frame(self.settings, bg=BG)
        adv_bar.pack(fill="x", pady=(0, 8))
        self.btn_more = tk.Button(
            adv_bar, text=self.tr("more") if not self._advanced_open else self.tr("less"),
            command=self._toggle_advanced, relief="flat", bd=0, bg=BG, fg=ACCENT,
            activebackground=BG, activeforeground=ACCENT_DARK, cursor="hand2",
            font=(self.font_family, 9, "underline"),
        )
        self.btn_more.pack(side="left")
        self._check(adv_bar, self.tr("opt_open"), self.var_open).pack(side="right", padx=(0, 2))

        self.adv_frame = tk.Frame(self.settings, bg=BG)
        self._build_advanced(self.adv_frame)
        self.adv_frame.pack(fill="x")
        if not self._advanced_open:
            self.adv_frame.pack_forget()

        # ④ 操作区
        actions = tk.Frame(self.bottom, bg=BG)
        actions.pack(fill="x", pady=(2, 6))
        self.actions = actions
        action_top = tk.Frame(actions, bg=BG)
        action_top.pack(fill="x")
        action_sub = tk.Frame(actions, bg=BG)
        action_sub.pack(fill="x", pady=(4, 0))
        self.btn_start = tk.Button(
            action_top, text=self.tr("start"), command=self._primary,
            bg=ACCENT, fg="white", activebackground=ACCENT_DARK, activeforeground="white",
            relief="flat", bd=0, cursor="hand2", padx=26, pady=9,
            font=(self.font_family, 11, "bold"),
        )
        self.btn_start.pack(side="left")
        self.btn_open_report = ttk.Button(action_top, text=self.tr("open_report"),
                                          command=self._open_last, state="disabled",
                                          style="Action.TButton")
        self.btn_open_report.pack(side="left", padx=(10, 0))
        self.btn_open_out = ttk.Button(action_top, text=self.tr("open_out"), command=self.open_output,
                                       style="Action.TButton")
        self.btn_open_out.pack(side="left", padx=(6, 0))
        self.btn_preflight = ttk.Button(action_top, text=self.tr("preflight"), command=self.preflight,
                                        style="Action.TButton")
        self.btn_preflight.pack(side="left", padx=(6, 0))
        self.btn_issues = ttk.Button(action_top, text=self.tr("view_issues"),
                                     command=self._open_issues, state="disabled",
                                     style="Action.TButton")
        self.btn_issues.pack(side="left", padx=(6, 0))
        self.btn_help = ttk.Button(action_sub, text=self.tr("help"), command=self.show_help,
                                   style="Action.TButton")
        self.btn_help.pack(side="left", padx=(0, 0))
        self.btn_reset = ttk.Button(action_sub, text=self.tr("reset"), command=self.reset_defaults,
                                    style="Action.TButton")
        self.btn_reset.pack(side="left", padx=(6, 0))

        self.progress = ttk.Progressbar(self.bottom, mode="determinate", maximum=100,
                                        style="Blue.Horizontal.TProgressbar")
        self.progress.pack(fill="x", pady=(2, 4))
        status_row = tk.Frame(self.bottom, bg=BG)
        status_row.pack(fill="x", pady=(0, 8))
        tk.Label(status_row, textvariable=self.var_status, bg=BG, fg="#374151",
                 font=(self.font_family, 9), anchor="w").pack(side="left", fill="x", expand=True)
        self.btn_retry = ttk.Button(status_row, text=self.tr("retry"),
                                    command=self.retry_failed, state="disabled")
        self.btn_retry.pack(side="right")

        log_card = self._card(self.log_holder, self.tr("log_title"), pad=10)
        log_card.master.pack_configure(fill="both", expand=True, pady=(6, 0))
        self.log = ScrolledText(log_card, height=5, font=(self.font_family, 9),
                                bg="#0F172A", fg="#D7E0F0", insertbackground="white",
                                relief="flat", bd=0, wrap="word")
        self.log.pack(fill="both", expand=True)
        self.log.configure(state="disabled")
        for line in self._log_lines[-200:]:
            self._append_log(line)
        self._on_layout_mode()
        self.root.after(180, self._relayout)

    def _on_canvas_configure(self, event):
        try:
            self.canvas.itemconfigure(self._settings_item, width=max(200, event.width - 40))
        except Exception:
            pass
        self._schedule_relayout()

    def _schedule_relayout(self):
        try:
            if self._relayout_job is not None:
                self.canvas.after_cancel(self._relayout_job)
            self._relayout_job = self.canvas.after(30, self._relayout)
        except Exception:
            pass

    def _relayout(self):
        """设置区按内容高度自适应，日志区吃掉剩余空间。"""
        self._relayout_job = None
        try:
            self.canvas.update_idletasks()
            self.settings.update_idletasks()
            body_h = self.body.winfo_height()
            if body_h < 200:
                return
            need = self.settings.winfo_reqheight()
            bottom_h = self.bottom.winfo_reqheight()
            avail = body_h - bottom_h - 96
            h = max(160, min(need, avail))
            self._dbg = (body_h, bottom_h, need, avail, h)
            self.canvas.configure(height=h)
            self.canvas.itemconfigure(self._settings_item, width=max(200, self.canvas.winfo_width() - 40))
            self.canvas.configure(scrollregion=self.canvas.bbox("all"))
            if need > h + 2:
                self.vbar.grid()
            else:
                self.vbar.grid_remove()
                self.canvas.yview_moveto(0)
        except Exception:
            pass

    def _on_layout_mode(self):
        fixed = self.var_layout_mode.get() == "fixed"
        try:
            self._pp_combo.configure(state="disabled" if fixed else "readonly")
            self._sp_cols.configure(state="normal" if fixed else "disabled")
            self._sp_rows.configure(state="normal" if fixed else "disabled")
        except Exception:
            pass
        self._on_grid_change()

    def _on_grid_change(self):
        try:
            cols = max(1, min(10, int(self.var_cols.get() or 4)))
        except (ValueError, tk.TclError):
            cols = 4
        try:
            rows = max(1, min(8, int(self.var_rows.get() or 3)))
        except (ValueError, tk.TclError):
            rows = 3
        per = cols * rows
        fixed = self.var_layout_mode.get() == "fixed"
        if fixed and self.var_per_page.get() != str(per):
            self.var_per_page.set(str(per))
        try:
            self._lbl_grid.configure(
                text=self.tr("grid_result", c=cols, r=rows, p=per))
        except Exception:
            pass
        self._schedule_relayout()

    def _on_wheel(self, event):
        try:
            self.canvas.yview_scroll(int(-event.delta / 120), "units")
        except Exception:
            pass

    def _build_advanced(self, parent):
        card = self._card(parent, self.tr("grp_meta"))
        # 客户 / 测试人 / 起始序号
        row = tk.Frame(card, bg="white")
        row.pack(fill="x", pady=3)
        tk.Label(row, text=self.tr("customer"), bg="white", fg="#4B5563", width=13,
                 anchor="w", font=(self.font_family, 10)).pack(side="left")
        ttk.Entry(row, textvariable=self.var_customer, width=22).pack(side="left", padx=(0, 14))
        tk.Label(row, text=self.tr("tester"), bg="white", fg="#4B5563", width=13,
                 anchor="w", font=(self.font_family, 10)).pack(side="left")
        ttk.Entry(row, textvariable=self.var_tester, width=22).pack(side="left")

        row = tk.Frame(card, bg="white")
        row.pack(fill="x", pady=3)
        tk.Label(row, text=self.tr("seq"), bg="white", fg="#4B5563", width=13,
                 anchor="w", font=(self.font_family, 10)).pack(side="left")
        ttk.Entry(row, textvariable=self.var_seq, width=6).pack(side="left", padx=(0, 14))
        tk.Label(row, text=self.tr("rule"), bg="white", fg="#4B5563", width=13,
                 anchor="w", font=(self.font_family, 10)).pack(side="left")
        ttk.Entry(row, textvariable=self.var_rule).pack(side="left", fill="x", expand=True)
        tk.Label(card, text=self.tr("rule_hint"), bg="white", fg="#9CA3AF",
                 font=(self.font_family, 8), anchor="w").pack(fill="x", padx=(100, 0))

        for label_key, var, is_dir in (
            ("excel", self.var_excel, False),
            ("template", self.var_template, False),
        ):
            row = tk.Frame(card, bg="white")
            row.pack(fill="x", pady=3)
            tk.Label(row, text=self.tr(label_key), bg="white", fg="#4B5563", width=13,
                     anchor="w", font=(self.font_family, 10)).pack(side="left")
            ttk.Entry(row, textvariable=var).pack(side="left", fill="x", expand=True)
            if label_key == "excel":
                ttk.Button(row, text=self.tr("browse"), width=8,
                           command=self._browse_excel).pack(side="left", padx=(8, 0))
                ttk.Button(row, text=self.tr("excel_none"), width=12,
                           command=lambda: self.var_excel.set("")).pack(side="left", padx=(6, 0))
            elif label_key == "template":
                ttk.Button(row, text=self.tr("browse"), width=8,
                           command=self._browse_template).pack(side="left", padx=(8, 0))
                ttk.Button(row, text=self.tr("template_cfg"),
                           command=self.open_template_dialog).pack(side="left", padx=(6, 0))
            else:
                ttk.Button(row, text=self.tr("browse"), width=8,
                           command=self._browse_output).pack(side="left", padx=(8, 0))

    # ---------------- 交互 ----------------
    def _toggle_advanced(self):
        self._advanced_open = not self._advanced_open
        if self._advanced_open:
            self.adv_frame.pack(fill="x")
            self.btn_more.configure(text=self.tr("less"))
            self._schedule_relayout()
        else:
            self.adv_frame.pack_forget()
            self.btn_more.configure(text=self.tr("more"))
            self.canvas.yview_moveto(0)
            self._schedule_relayout()

    def _on_lang_change(self, event=None):
        try:
            idx = self._lang_combo.current()
        except Exception:
            idx = 0
        code = LANG_CODES[idx] if 0 <= idx < len(LANG_CODES) else "zh"
        self.lang = code
        self.font_family = "Microsoft YaHei UI" if code == "zh" else "Segoe UI"
        self.cfg["ui_lang"] = code
        self._lang_index = idx
        open_adv = self._advanced_open
        self._advanced_open = False
        self._init_style()
        self._build()
        if open_adv:
            self._toggle_advanced()
        self.var_status.set(self.tr("ready"))

    def _report_lang_index(self):
        cur = normalize_lang(self.var_report_lang.get())
        for i, (code, _) in enumerate(REPORT_LANG_CHOICES):
            if code == cur:
                return i
        return 0

    def _on_report_lang(self, event=None):
        idx = self._report_combo.current()
        if 0 <= idx < len(REPORT_LANG_CHOICES):
            self.var_report_lang.set(REPORT_LANG_CHOICES[idx][0])

    def _on_per_page(self, event=None):
        idx = self._pp_combo.current()
        if 0 <= idx < len(PER_PAGE_CHOICES):
            self.var_per_page.set(PER_PAGE_CHOICES[idx])

    def _browse_photo(self):
        path = filedialog.askdirectory(title=self.tr("photo_label"), initialdir=self.var_photo.get() or str(Path.home()))
        if path:
            self.var_photo.set(path)
            self._schedule_scan()

    def _browse_excel(self):
        path = filedialog.askopenfilename(
            title=self.tr("excel"),
            filetypes=[("Excel / CSV", "*.xlsx *.xlsm *.csv"), ("All files", "*.*")],
        )
        if path:
            self.var_excel.set(path)

    def _browse_template(self):
        path = filedialog.askopenfilename(title=self.tr("template"), filetypes=[("PowerPoint", "*.pptx")])
        if path:
            self.var_template.set(path)

    def _browse_output(self):
        path = filedialog.asksaveasfilename(
            title=self.tr("output"), defaultextension=".pptx",
            filetypes=[("PowerPoint", "*.pptx")],
            initialfile=Path(self.var_output.get() or "Tear_down_record_output.pptx").name,
        )
        if path:
            self.var_output.set(path)

    # ---------------- 默认值 ----------------
    def _auto_defaults(self):
        changed = False
        if not self.var_photo.get():
            found = find_photo_dir()
            if found:
                self.var_photo.set(found)
                changed = True
        if not self.var_output.get():
            self.var_output.set(str(default_output()))
            changed = True
        if not self.var_template.get():
            self.var_template.set(str(find_template(self.cfg.get("template", "背景.pptx"))))
            changed = True
        if not self.var_excel.get():
            found = find_record_sheet(self.var_photo.get())
            if found:
                self.var_excel.set(found)
        if changed and self.var_photo.get():
            self.var_status.set(self.tr("auto"))
        self._schedule_scan()

    def _schedule_scan(self):
        if getattr(self, "_scan_job", None):
            try:
                self.root.after_cancel(self._scan_job)
            except Exception:
                pass
        self._scan_job = self.root.after(500, self._scan_photos)

    def _scan_photos(self):
        path = self.var_photo.get().strip()
        if not path or not Path(path).is_dir():
            self.var_scan.set("")
            if hasattr(self, "lbl_scan"):
                self.lbl_scan.configure(text="")
            return
        self.var_scan.set(self.tr("scanning"))
        if hasattr(self, "lbl_scan"):
            self.lbl_scan.configure(text=self.tr("scanning"))

        def work(p=path):
            try:
                recs = scan_photos(p)
                total = sum(len(r.photos) for r in recs)
                self.queue.put(("scan", (len(recs), total)))
            except Exception as exc:
                self.queue.put(("scan", (0, 0, str(exc))))

        threading.Thread(target=work, daemon=True).start()

    def _apply_scan(self, payload):
        sns, photos = payload[0], payload[1]
        if sns and photos:
            text = self.tr("scan_done", sns=sns, photos=photos)
        else:
            text = self.tr("scan_none")
        self.var_scan.set(text)
        if hasattr(self, "lbl_scan"):
            self.lbl_scan.configure(text=text, fg="#2E6BE6" if sns and photos else "#B45309")

    def _on_photo_var(self, *args):
        self._schedule_scan()

    # ---------------- 生成 ----------------
    def _collect(self):
        cfg = dict(self.cfg)
        cfg["ui_lang"] = self.lang
        cfg["report_lang"] = normalize_lang(self.var_report_lang.get())
        try:
            group = pipeline.normalize_group_by(self.var_group.get())
        except Exception:
            group = "single"
        if group not in GROUP_ORDER:
            group = "single"
        cfg["group_by"] = group
        cfg["mode"] = "per_sn" if group == "sn" else "single"
        if self.var_layout_mode.get() == "fixed":
            try:
                cols = max(1, min(10, int(self.var_cols.get() or 4)))
            except ValueError:
                cols = 4
            try:
                rows = max(1, min(8, int(self.var_rows.get() or 3)))
            except ValueError:
                rows = 3
            cfg["layout_mode"] = "fixed"
            cfg["grid_cols"] = cols
            cfg["grid_rows"] = rows
            cfg["photos_per_page"] = cols * rows
        else:
            cfg["layout_mode"] = "auto"
            try:
                cfg["photos_per_page"] = int(self.var_per_page.get() or 12)
            except ValueError:
                cfg["photos_per_page"] = 12
            cfg["grid_cols"] = int(self.cfg.get("grid_cols", 4) or 4)
            cfg["grid_rows"] = int(self.cfg.get("grid_rows", 3) or 3)
        cfg["include_cover"] = bool(self.var_cover.get())
        cfg["include_summary"] = bool(self.var_summary.get())
        cfg["include_info"] = bool(self.var_info.get())
        cfg["include_bom"] = bool(self.var_bom.get())
        cfg["include_issues"] = bool(self.var_issues.get())
        cfg["show_caption"] = bool(self.var_caption.get())
        cfg["compress"] = bool(self.var_compress.get())
        cfg["open_after"] = bool(self.var_open.get())
        cfg["customer"] = self.var_customer.get().strip()
        cfg["tester"] = self.var_tester.get().strip()
        rule = self.var_rule.get().strip()
        if rule:
            cfg["report_rule"] = rule
        try:
            cfg["seq_start"] = int(self.var_seq.get() or 1)
        except ValueError:
            cfg["seq_start"] = 1
        cfg["last_photo"] = self.var_photo.get().strip()
        cfg["last_output"] = self.var_output.get().strip()
        cfg["last_excel"] = self.var_excel.get().strip()
        cfg["template_path"] = self.var_template.get().strip()
        for key in ("_last_photo", "_last_output", "_last_excel", "_template_path"):
            cfg.pop(key, None)
        return cfg

    def start(self):
        if self.running:
            self._cancel()
            return
        photo = self.var_photo.get().strip()
        if not photo:
            messagebox.showwarning(APP_TITLE, self.tr("need_photo"))
            return
        if not Path(photo).is_dir():
            messagebox.showerror(APP_TITLE, self.tr("missing_photo", path=photo))
            return
        cfg = self._collect()
        out = cfg.get("last_output") or ""
        if not out:
            out = str(default_output())
        if not Path(out).suffix:
            out += ".pptx"
            self.var_output.set(out)
        template = cfg.get("template_path") or ""
        if not template or not Path(template).exists():
            template = str(find_template(cfg.get("template", "背景.pptx")))
        if not Path(template).exists():
            messagebox.showerror(APP_TITLE, self.tr("err_template", path=template))
            return
        tpl = Path(template)
        self.var_template.set(str(tpl))
        cfg["template"] = tpl.name if tpl.parent in (app_dir(), bundled_dir()) else str(tpl)
        cfg["template_path"] = str(tpl)
        cfg["_template_path"] = str(tpl)
        cfg["last_output"] = out
        try:
            Path(out).parent.mkdir(parents=True, exist_ok=True)
        except Exception:
            pass
        self.cfg = cfg
        self._save_settings()
        self._begin_running()
        self._append_log("▶ %s" % photo)
        if cfg.get("last_excel"):
            self._append_log("  %s: %s" % (self.tr("log_excel_label"), cfg.get("last_excel")))
        self._append_log("  %s: %s" % (self.tr("log_output_label"), out))
        threading.Thread(target=self._work, args=(photo, cfg.get("last_excel") or "", out, cfg), daemon=True).start()

    def _work(self, photo, excel, out, cfg):
        def progress(msg, pct=None):
            if self.cancel_evt.is_set():
                raise RuntimeError(self.tr("cancelled"))
            self.queue.put(("progress", (str(msg), pct)))

        try:
            data, report = pipeline.prepare(photo, excel, cfg, out, cfg.get("_template_path"), progress=progress)
            records = data.get("records", [])
            book = data.get("book")
            for w in getattr(book, "warnings", []) or []:
                self.queue.put(("log", "⚠ " + str(w)))
            if excel:
                stats = data.get("stats") or {}
                if stats.get("matched") is not None:
                    self.queue.put(("log", self.tr(
                        "match_stats", matched=stats.get("matched", 0),
                        missed=stats.get("missed", 0))))
            issues = report.get("issues") or []
            issue_path = ""
            if issues:
                issue_path = str(health.write_issue_report(
                    health.issues_filename(out), issues, self.lang))
            for it in issues[:8]:
                mark = "✖" if it.get("severity") == "error" else "⚠"
                self.queue.put(("log", "  %s %s" % (mark, health.issue_text(self.lang, it))))
            if len(issues) > 8:
                self.queue.put(("log", "  ... +%d" % (len(issues) - 8)))
            if report.get("fatal"):
                errs = [health.issue_text(self.lang, i) for i in issues
                        if i.get("severity") == "error"]
                msg = "\n".join(errs[:5]) or self.tr("scan_none")
                if issue_path:
                    msg += "\n" + self.tr("issues_file", path=issue_path)
                locked = any(i.get("severity") == "error"
                             and i.get("code") == "output_locked" for i in issues)
                self.queue.put(("error_locked" if locked else "error", msg))
                return
            self.queue.put(("progress", (self.tr("loaded", n=len(records)), 15)))
            results = pipeline.generate(records, cfg, out, progress=progress, issues=issues)
            summary = pipeline.summarize(records, results)
            issue_path, report = self._finalize_issues(out, issues, report, summary, issue_path)
            self._retry_state = (list(records), dict(cfg), out, list(issues))
            self.queue.put(("done", (results, summary, issue_path, len(issues), report)))
        except Exception as exc:
            if self.cancel_evt.is_set():
                self.queue.put(("cancelled", None))
                return
            if cfg.get("verbose"):
                traceback.print_exc()
            if isinstance(exc, pipeline.OutputLockedError):
                self.queue.put(("error_locked", str(exc)))
            else:
                self.queue.put(("error", str(exc)))

    def _poll(self):
        try:
            while True:
                kind, payload = self.queue.get_nowait()
                if kind == "log":
                    self._append_log(str(payload))
                elif kind == "progress":
                    msg, pct = payload
                    self._append_log("  " + msg)
                    if pct is not None:
                        self._status_pct = max(self._status_pct, int(pct))
                        try:
                            self.progress.configure(value=self._status_pct)
                        except Exception:
                            pass
                elif kind == "scan":
                    self._apply_scan(payload)
                elif kind == "preflight":
                    self._on_preflight_result(payload)
                elif kind == "done":
                    self._on_done(*payload)
                elif kind == "cancelled":
                    self._on_cancelled()
                elif kind == "error_locked":
                    self._on_error(str(payload), locked=True)
                elif kind == "error":
                    self._on_error(str(payload))
        except queue.Empty:
            pass
        self.root.after(120, self._poll)

    def _finalize_issues(self, out, issues, report, summary, issue_path=""):
        failed = []
        seen = set()
        for f in list((summary or {}).get("failures") or []):
            if not isinstance(f, dict):
                continue
            key = (str(f.get("path") or ""), str(f.get("error") or ""))
            if key in seen:
                continue
            seen.add(key)
            failed.append(f)
        rep = dict(report or {})
        rep["failed_photos"] = failed
        if failed or issues:
            try:
                issue_path = str(health.write_issue_report(
                    health.issues_filename(out), issues, self.lang,
                    failures=failed, summary=summary))
            except Exception:
                pass
            return issue_path, rep
        if issue_path:
            try:
                Path(issue_path).unlink(missing_ok=True)
            except OSError:
                pass
        return "", rep

    def _rows_text(self, results):
        names = []
        for item in results:
            f = item.get("file") or ""
            names.append(Path(f).name if f else "")
        return ", ".join(n for n in names if n)

    def _on_done(self, results, summary, issue_path="", issue_count=0, report=None):
        self.running = False
        self.cancel_evt.clear()
        self.results = results
        self._done_state = True
        self._last_summary = summary or {}
        self._last_report = report or {}
        self._last_issues_path = issue_path or ""
        for item in results:
            if item.get("file"):
                self._last_file = str(item["file"])
                break
        self.btn_start.configure(state="normal", bg=ACCENT, text=self.tr("start"))
        self.btn_open_report.configure(state="normal" if self._last_file else "disabled")
        self.btn_preflight.configure(state="normal")
        self.btn_issues.configure(
            state="normal" if (issue_path and Path(issue_path).exists()) else "disabled")
        try:
            self.progress.configure(value=100)
        except Exception:
            pass
        text = self.tr("done", pages=summary.get("pages", 0),
                       photos=summary.get("photos", 0), sns=summary.get("sns", 0))
        self.var_status.set(text)
        self._append_log("✅ " + text)
        self._append_log("   %s" % self._rows_text(results))
        failures = list(summary.get("failures") or [])
        if failures:
            self._append_log("   ⚠ " + self.tr("partial", n=len(failures)))
        if issue_count:
            self._append_log("   " + self.tr(
                "issues_found", e=(report or {}).get("errors", 0),
                w=(report or {}).get("warnings", 0)))
        if issue_path:
            self._append_log("   " + self.tr("issues_file", path=issue_path))
        failed_photos = list((report or {}).get("failed_photos") or [])
        self.btn_retry.configure(
            state="normal" if (failures or failed_photos) else "disabled")
        if not self.var_output.get().strip():
            for item in results:
                if item.get("file"):
                    self.var_output.set(str(item["file"]))
                    break
        self._save_settings()
        if self.var_open.get() and results:
            self._open_last()

    def _on_error(self, msg, locked=False):
        self.running = False
        self.cancel_evt.clear()
        self.btn_start.configure(state="normal", bg=ACCENT, text=self.tr("start"))
        try:
            self.btn_preflight.configure(state="normal")
            self.btn_open_report.configure(
                state="normal" if (self._last_file and Path(self._last_file).exists()) else "disabled")
        except Exception:
            pass
        self.var_status.set(self.tr("failed", msg=msg))
        self._append_log("❌ " + msg)
        messagebox.showerror(APP_TITLE, msg)
        if locked:
            try:
                if messagebox.askyesno(APP_TITLE, self.tr("relocate_output")):
                    self._browse_output()
            except Exception:
                pass

    def _cancel(self):
        if not self.running:
            return
        self.cancel_evt.set()
        self.var_status.set(self.tr("cancel"))
        self._append_log("… " + self.tr("cancel"))

    def _primary(self):
        if self.running:
            self._cancel()
            return
        self.start()

    def _on_cancelled(self):
        self.running = False
        self.cancel_evt.clear()
        self.btn_start.configure(state="normal", bg=ACCENT, text=self.tr("start"))
        try:
            self.btn_preflight.configure(state="normal")
            self.btn_open_report.configure(
                state="normal" if (self._last_file and Path(self._last_file).exists()) else "disabled")
            self.btn_retry.configure(state="disabled")
        except Exception:
            pass
        self.var_status.set(self.tr("cancelled"))
        self._append_log("⏹ " + self.tr("cancelled"))

    def _open_last(self):
        if len([r for r in self.results if r.get("file")]) > 1:
            self.open_output()
            return
        target = self._last_file or ""
        if not target or not Path(target).exists():
            self.open_output()
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(str(target))  # noqa: S606
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(target)])
            else:
                subprocess.Popen(["xdg-open", str(target)])
        except Exception as exc:
            messagebox.showerror(APP_TITLE, str(exc))

    def open_output(self):
        target = ""
        for item in self.results:
            if item.get("file"):
                target = str(Path(item["file"]).parent)
                break
        if not target:
            out = self.var_output.get().strip()
            target = str(Path(out).parent) if out else str(app_dir())
        try:
            if sys.platform.startswith("win"):
                os.startfile(target)  # noqa: S606
            elif sys.platform == "darwin":
                subprocess.Popen(["open", target])
            else:
                subprocess.Popen(["xdg-open", target])
        except Exception as exc:
            messagebox.showerror(APP_TITLE, str(exc))

    def show_help(self):
        win = tk.Toplevel(self.root)
        win.title(self.tr("help_title"))
        win.geometry("900x740")
        win.configure(bg="white")
        if getattr(self, "_icon_img", None) is not None:
            try:
                win.iconphoto(False, self._icon_img)
            except Exception:
                pass
        box = ScrolledText(win, wrap="word", font=(self.font_family, 10),
                           relief="flat", bd=0, padx=16, pady=14)
        box.pack(fill="both", expand=True)
        text = HELP.get(self.lang, HELP["zh"]).replace("{ver}", VERSION)
        box.insert("1.0", text)
        box.configure(state="disabled")

    def reset_defaults(self):
        try:
            self.cfg = load_config(None)
        except Exception:
            pass
        self.var_customer.set("")
        self.var_tester.set("")
        self.var_rule.set("TR-{yyyymmdd}-{seq:03d}")
        self.var_seq.set("1")
        self.var_per_page.set("12")
        self.var_layout_mode.set("auto")
        self.var_cols.set("4")
        self.var_rows.set("3")
        self.var_cover.set(True)
        self.var_summary.set(True)
        self.var_info.set(True)
        self.var_bom.set(True)
        self.var_issues.set(False)
        self.var_caption.set(True)
        self.var_compress.set(True)
        self.var_mode.set("single")
        self.var_group.set("single")
        self.var_group_label.set(self.tr("group_single"))
        self.var_report_lang.set("en")
        self.var_excel.set("")
        self.var_output.set(str(default_output()))
        self.var_template.set(str(find_template(self.cfg.get("template", "背景.pptx"))))
        self._retry_state = None
        self._last_report = {}
        try:
            self._pp_combo.current(2)
            self._report_combo.current(0)
            if hasattr(self, "_group_combo"):
                self._group_combo.current(0)
            self.btn_retry.configure(state="disabled")
        except Exception:
            pass
        self.var_status.set(self.tr("ready"))
        self._save_settings()

    def _log_clear(self):
        self._log_lines = []
        if hasattr(self, "log"):
            self.log.configure(state="normal")
            self.log.delete("1.0", "end")
            self.log.configure(state="disabled")

    def _append_log(self, line):
        self._log_lines.append(line)
        if not hasattr(self, "log"):
            return
        try:
            self.log.configure(state="normal")
            self.log.insert("end", line + "\n")
            self.log.see("end")
            self.log.configure(state="disabled")
        except Exception:
            pass

    def _on_close(self):
        try:
            self._save_settings()
        except Exception:
            pass
        self.root.destroy()
    # ---------------- V1.4 自动保存 / 分组 / 预检 / 重试 / 模板配置 ----------------
    def _bind_autosave(self):
        if getattr(self, "_traces_bound", False):
            return
        self._traces_bound = True
        for var in (
            self.var_photo, self.var_output, self.var_excel, self.var_template,
            self.var_group, self.var_report_lang, self.var_per_page,
            self.var_layout_mode, self.var_cols, self.var_rows, self.var_cover,
            self.var_summary, self.var_info, self.var_bom, self.var_issues,
            self.var_caption, self.var_compress, self.var_open, self.var_customer,
            self.var_tester, self.var_rule, self.var_seq,
        ):
            try:
                var.trace_add("write", lambda *a: self._schedule_save())
            except Exception:
                pass

    def _schedule_save(self):
        if getattr(self, "_save_job", None):
            try:
                self.root.after_cancel(self._save_job)
            except Exception:
                pass
        self._save_job = self.root.after(400, self._save_settings)

    def _save_settings(self):
        self._save_job = None
        try:
            cfg = self._collect()
            try:
                cfg["win_geometry"] = self.root.geometry()
            except Exception:
                pass
            save_user_config(cfg, self.config_file)
            self.cfg = cfg
            return True
        except Exception:
            return False

    def _on_group_change(self, event=None):
        try:
            idx = int(self._group_combo.current())
        except Exception:
            idx = -1
        if 0 <= idx < len(GROUP_ORDER):
            key = GROUP_ORDER[idx]
            self.var_group.set(key)
            self.var_group_label.set(self.tr("group_" + key))
            self.var_mode.set("per_sn" if key == "sn" else "single")
            self._schedule_save()

    def _begin_running(self):
        self.running = True
        self.cancel_evt.clear()
        self._done_state = False
        self._last_file = ""
        self._last_issues_path = ""
        self.results = []
        self._status_pct = 0
        self._last_summary = {}
        self._last_report = {}
        self._retry_state = None
        try:
            self.progress.configure(mode="determinate", value=0)
        except Exception:
            pass
        self.var_status.set(self.tr("running"))
        self.btn_start.configure(text=self.tr("cancel"), state="normal", bg="#B45309")
        for name in ("btn_open_report", "btn_preflight", "btn_issues", "btn_retry"):
            try:
                getattr(self, name).configure(state="disabled")
            except Exception:
                pass
        self._log_clear()

    def preflight(self):
        if self.running:
            return
        photo = self.var_photo.get().strip()
        if not photo:
            messagebox.showwarning(APP_TITLE, self.tr("need_photo"))
            return
        if not Path(photo).is_dir():
            messagebox.showerror(APP_TITLE, self.tr("missing_photo", path=photo))
            return
        cfg = self._collect()
        out = cfg.get("last_output") or ""
        if not out:
            out = str(default_output())
        if not Path(out).suffix:
            out += ".pptx"
            self.var_output.set(out)
        template = cfg.get("template_path") or ""
        if not template:
            template = str(find_template(cfg.get("template", "背景.pptx")))
        cfg["template_path"] = template
        cfg["_template_path"] = template
        cfg["last_output"] = out
        self.cfg = cfg
        self.btn_preflight.configure(state="disabled")
        self.var_status.set(self.tr("preflight_running"))
        self._append_log("🔎 " + self.tr("preflight_running"))
        threading.Thread(
            target=self._preflight_work,
            args=(photo, cfg.get("last_excel") or "", out, template, cfg),
            daemon=True,
        ).start()

    def _preflight_work(self, photo, excel, out, template, cfg):
        def progress(msg, pct=None):
            self.queue.put(("progress", (str(msg), pct)))
        try:
            data, report = pipeline.prepare(photo, excel, cfg, out, template, progress=progress)
            issues = report.get("issues") or []
            issue_path = ""
            if issues:
                issue_path = str(health.write_issue_report(
                    health.issues_filename(out), issues, self.lang))
            self.queue.put(("preflight", {
                "data": data, "report": report, "cfg": cfg,
                "out": out, "issue_path": issue_path,
            }))
        except Exception as exc:
            self.queue.put(("preflight", {"error": str(exc)}))

    def _on_preflight_result(self, payload):
        try:
            self.btn_preflight.configure(state="normal")
        except Exception:
            pass
        if payload.get("error"):
            msg = str(payload.get("error"))
            self.var_status.set(self.tr("failed", msg=msg))
            self._append_log("❌ " + msg)
            messagebox.showerror(APP_TITLE, msg)
            return
        rep = payload.get("report") or {}
        cfg = payload.get("cfg") or {}
        ip = payload.get("issue_path") or ""
        e = int(rep.get("errors", 0) or 0)
        w = int(rep.get("warnings", 0) or 0)
        text = self.tr("preflight_done", e=e, w=w)
        self.var_status.set(text)
        self._append_log("🔎 " + text)
        self._last_issues_path = ip
        try:
            self.btn_issues.configure(
                state="normal" if (ip and Path(ip).exists()) else "disabled")
        except Exception:
            pass
        self._show_preflight_window(rep, cfg, ip)
        if any(i.get("severity") == "error" and i.get("code") == "output_locked"
               for i in (rep.get("issues") or [])):
            try:
                if messagebox.askyesno(APP_TITLE, self.tr("relocate_output")):
                    self._browse_output()
            except Exception:
                pass

    def _format_issues(self, report, cfg=None):
        issues = (report or {}).get("issues") or []
        if not issues:
            return self.tr("issues_none")
        lines = []
        for i, it in enumerate(issues, 1):
            sev = self.tr("issue_error") if it.get("severity") == "error" else self.tr("issue_warn")
            lines.append("%d. [%s] %s" % (i, sev, health.issue_text(self.lang, it)))
        return "\n".join(lines)

    def _show_preflight_window(self, report, cfg=None, issue_path=""):
        win = tk.Toplevel(self.root)
        win.title(self.tr("issues_title"))
        win.geometry("920x620")
        win.configure(bg="white")
        self._preflight_win = win
        e = int((report or {}).get("errors", 0) or 0)
        w = int((report or {}).get("warnings", 0) or 0)
        tk.Label(win, text=self.tr("issues_found", e=e, w=w), bg="white",
                 fg="#111827", font=(self.font_family, 11, "bold"),
                 anchor="w").pack(fill="x", padx=14, pady=(12, 4))
        if issue_path:
            tk.Label(win, text=self.tr("issues_file", path=issue_path), bg="white",
                     fg="#6B7280", font=(self.font_family, 9),
                     anchor="w").pack(fill="x", padx=14, pady=(0, 4))
        box = ScrolledText(win, wrap="word", font=(self.font_family, 9),
                           relief="flat", bd=0, bg="#F9FAFB")
        box.pack(fill="both", expand=True, padx=14, pady=4)
        box.insert("1.0", self._format_issues(report, cfg))
        box.configure(state="disabled")
        ttk.Button(win, text=self.tr("tpl_close"),
                   command=win.destroy).pack(pady=8)

    def _open_path(self, target):
        try:
            if sys.platform.startswith("win"):
                os.startfile(str(target))  # noqa: S606
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(target)])
            else:
                subprocess.Popen(["xdg-open", str(target)])
        except Exception as exc:
            messagebox.showerror(APP_TITLE, str(exc))

    def _open_issues(self):
        path = self._last_issues_path
        if not path or not Path(path).exists():
            return
        self._open_path(path)

    def retry_failed(self):
        if self.running:
            return
        if not self._retry_state:
            self.var_status.set(self.tr("retry_none"))
            return
        records, cfg, out, issues = self._retry_state
        records = list(records)
        cfg = dict(cfg)
        issues = list(issues)
        old_ip = self._last_issues_path
        old_rep = self._last_report
        self._begin_running()
        self._last_issues_path = old_ip
        self._last_report = old_rep
        if old_ip and Path(old_ip).exists():
            try:
                self.btn_issues.configure(state="normal")
            except Exception:
                pass
        self._append_log("↻ " + self.tr("retry_log"))
        threading.Thread(
            target=self._retry_work,
            args=(records, cfg, out, issues, old_ip, old_rep),
            daemon=True,
        ).start()

    def _retry_work(self, records, cfg, out, issues, old_ip, old_rep):
        def progress(msg, pct=None):
            if self.cancel_evt.is_set():
                raise RuntimeError(self.tr("cancelled"))
            self.queue.put(("progress", (str(msg), pct)))
        try:
            self.queue.put(("progress", (self.tr("loaded", n=len(records)), 15)))
            results = pipeline.generate(records, cfg, out, progress=progress, issues=issues)
            summary = pipeline.summarize(records, results)
            ip, rep = self._finalize_issues(out, issues, old_rep or {}, summary, old_ip or "")
            self._retry_state = (list(records), dict(cfg), out, list(issues))
            self.queue.put(("done", (results, summary, ip, len(issues), rep)))
        except Exception as exc:
            if self.cancel_evt.is_set():
                self.queue.put(("cancelled", None))
                return
            if cfg.get("verbose"):
                traceback.print_exc()
            if isinstance(exc, pipeline.OutputLockedError):
                self.queue.put(("error_locked", str(exc)))
            else:
                self.queue.put(("error", str(exc)))

    def _pick_logo(self, var):
        path = filedialog.askopenfilename(
            title=self.tr("tpl_browse"),
            filetypes=[("Image", "*.png *.jpg *.jpeg *.bmp *.gif *.webp"), ("All files", "*.*")],
        )
        if path:
            var.set(path)

    def open_template_dialog(self):
        win = tk.Toplevel(self.root)
        win.title(self.tr("tpl_title"))
        win.geometry("840x800")
        win.configure(bg="white")
        self._tpl_win = win
        tpl_var = tk.StringVar(value=self.tr(
            "tpl_current", path=self.var_template.get() or "-"))
        tk.Label(win, textvariable=tpl_var, bg="white", fg="#374151",
                 font=(self.font_family, 10), anchor="w").pack(
            fill="x", padx=14, pady=(12, 4))
        btnbar = tk.Frame(win, bg="white")
        btnbar.pack(side="bottom", fill="x", padx=14, pady=(4, 12))
        status = ScrolledText(win, height=4, wrap="word",
                              font=(self.font_family, 9), relief="flat", bd=0,
                              bg="#F9FAFB")
        status.pack(side="bottom", fill="x", padx=14, pady=(4, 4))
        status.configure(state="disabled")
        body = tk.Frame(win, bg="white")
        body.pack(fill="both", expand=True, padx=14, pady=4)
        body.grid_columnconfigure(1, weight=1)
        base = self._collect()
        dlg_vars = {}
        labels = TPL_LABELS.get(self.lang, TPL_LABELS["zh"])
        for r, (key, label) in enumerate(tplmod.STYLE_FIELDS):
            tk.Label(body, text=labels.get(key, label), bg="white", fg="#4B5563",
                     font=(self.font_family, 10), anchor="w", width=20).grid(
                row=r, column=0, sticky="w", pady=1)
            val = base.get(key, "")
            sv = tk.StringVar(value="" if val is None else str(val))
            dlg_vars[key] = sv
            ttk.Entry(body, textvariable=sv).grid(
                row=r, column=1, sticky="we", padx=(8, 6), pady=1)
            if key == "logo_path":
                ttk.Button(body, text=self.tr("tpl_browse"),
                           command=lambda s=sv: self._pick_logo(s)).grid(
                    row=r, column=2, sticky="w")

        def set_status(text):
            status.configure(state="normal")
            status.delete("1.0", "end")
            status.insert("1.0", text)
            status.configure(state="disabled")

        def build_cfg():
            cfg = self._collect()
            for key, sv in dlg_vars.items():
                val = sv.get().strip()
                if key in ("title_font", "caption_font", "photos_per_page"):
                    try:
                        cfg[key] = int(val)
                    except ValueError:
                        cfg[key] = val
                else:
                    cfg[key] = val
            return cfg

        def run_check():
            cfg = build_cfg()
            res = tplmod.validate_all(cfg, self.var_template.get())
            out = []
            n_err = len(res.get("errors") or []) + len(res.get("style_errors") or [])
            out.append(self.tr("tpl_errors", n=n_err) if n_err else self.tr("tpl_ok"))
            for e in res.get("errors") or []:
                out.append("✖ " + str(e))
            for w in res.get("warnings") or []:
                out.append("⚠ " + str(w))
            for chk in res.get("style_checks") or []:
                st = chk.get("status")
                mark = "✔" if st == "ok" else ("ℹ" if st == "info" else "✖")
                out.append("%s %s: %s" % (mark, chk.get("label"), chk.get("detail")))
            return cfg, res, out, n_err

        def do_check():
            cfg, res, out, n_err = run_check()
            set_status("\n".join(out))

        def do_save():
            cfg, res, out, n_err = run_check()
            if n_err:
                set_status("\n".join(out))
                return
            for key in dlg_vars:
                self.cfg[key] = cfg[key]
            self.cfg["template"] = self.var_template.get()
            self.cfg["template_path"] = self.var_template.get()
            try:
                pp = str(cfg.get("photos_per_page", 12))
                self.var_per_page.set(pp)
                vals = [str(v) for v in (self._pp_combo.cget("values") or [])]
                if pp not in vals:
                    vals.append(pp)
                    vals.sort(key=lambda x: int(x) if x.isdigit() else 9999)
                    self._pp_combo.configure(values=vals)
                if pp in vals:
                    self._pp_combo.current(vals.index(pp))
            except Exception:
                pass
            self.var_layout_mode.set("auto")
            try:
                self._on_layout_mode()
            except Exception:
                pass
            self._save_settings()
            set_status(self.tr("tpl_saved") + "\n" + out[0])

        def do_import():
            path = filedialog.askopenfilename(
                title=self.tr("tpl_import"),
                filetypes=[("PowerPoint", "*.pptx"), ("All files", "*.*")],
            )
            if not path:
                return
            self.var_template.set(path)
            self.cfg["template"] = path
            self.cfg["template_path"] = path
            tpl_var.set(self.tr("tpl_current", path=path))
            self._schedule_save()
            set_status(self.tr("tpl_imported", name=Path(path).name))

        ttk.Button(btnbar, text=self.tr("tpl_import"), command=do_import).pack(side="left")
        ttk.Button(btnbar, text=self.tr("tpl_check"), command=do_check).pack(side="left", padx=(8, 0))
        ttk.Button(btnbar, text=self.tr("tpl_save"), command=do_save).pack(side="left", padx=(8, 0))
        ttk.Button(btnbar, text=self.tr("tpl_close"), command=win.destroy).pack(side="right")
        set_status(self.tr("tpl_current", path=self.var_template.get() or "-"))


def main(argv=None) -> int:
    args = build_parser().parse_args(argv)
    cli_only = {k for k, v in vars(args).items()
                if k not in ("cli", "config") and v not in (None, False, "")}
    if args.cli or cli_only:
        return run_cli(args)
    if sys.platform.startswith("win"):
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_ID)
        except Exception:
            pass
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    root = tk.Tk()
    App(root, config_path=args.config)
    root.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
