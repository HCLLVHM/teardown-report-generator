# -*- coding: utf-8 -*-
"""拆机报告生成器 V1.3 —— 图形界面（图标 / 默认值 / 一键生成 / 三语）。

用法：
    python 拆机报告生成器.py            打开界面
    python 拆机报告生成器.py --help     参数说明
"""
from __future__ import annotations

import argparse
import ctypes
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

from core import VERSION, i18n, pipeline
from core.config import app_dir, bundled_dir, find_template, load_config, save_user_config
from core.config import config_path as user_config_path
from core.i18n import normalize_lang
from core.photos import scan_photos

APP_TITLE = "拆机报告生成器"
APP_ID = "HCLStudio.TeardownReportGenerator"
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
    p.add_argument("--mode", choices=["single", "per-sn"], default="single")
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
    return p


def run_cli(args) -> int:
    cfg = load_config(args.config)
    if args.report_lang:
        cfg["report_lang"] = args.report_lang
    cfg["mode"] = "per_sn" if args.mode == "per-sn" else "single"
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
            raise SystemExit("--grid expects COLxROW, e.g. 4x3")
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
    if not Path(template).exists():
        print("ERROR: template not found: %s" % template)
        return 2
    cfg["_template_path"] = str(template)
    out = args.output or str(default_output())
    photo = args.input or find_photo_dir()
    if not photo or not Path(photo).is_dir():
        print("ERROR: photo folder not found; pass -i <folder>")
        return 2
    excel = args.excel if args.excel is not None else find_record_sheet(photo)

    def progress(msg, pct=None):
        print("  %s" % msg)

    try:
        data = pipeline.load_records(photo, excel, cfg)
        records = data["records"]
        if not records:
            print("ERROR: no usable photos found")
            return 3
        results = pipeline.generate(records, cfg, out, progress=progress)
        summary = pipeline.summarize(records, results)
        print("DONE: %d pages / %d photos / %d SNs"
              % (summary["pages"], summary["photos"], summary["sns"]))
        for item in results:
            print("   📄", item.get("file"))
        if summary.get("failures"):
            print("   WARN: %d images skipped" % len(summary["failures"]))
        return 0
    except Exception as exc:
        if args.verbose:
            traceback.print_exc()
        print("ERROR: %s" % exc)
        return 1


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
        self.var_photo = tk.StringVar(value=c.get("_last_photo", "") or "")
        saved_tpl = c.get("_template_path", "") or ""
        if not saved_tpl or not Path(saved_tpl).exists():
            saved_tpl = str(find_template(c.get("template", "背景.pptx")))
        self.var_template = tk.StringVar(value=saved_tpl)
        self.var_output = tk.StringVar(value=c.get("_last_output", "") or "")
        self.var_excel = tk.StringVar(value=c.get("_last_excel", "") or "")
        self.var_mode = tk.StringVar(value=c.get("mode", "single"))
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
        self.var_customer = tk.StringVar(value=c.get("customer", "") or "")
        self.var_tester = tk.StringVar(value=c.get("tester", "") or "")
        self.var_rule = tk.StringVar(value=c.get("report_rule", "TR-{yyyymmdd}-{seq:03d}"))
        self.var_seq = tk.StringVar(value=str(c.get("seq_start", 1)))
        self.var_status = tk.StringVar(value="")
        self.var_scan = tk.StringVar(value="")
        self._lang_index = LANG_INDEX.get(self.lang, 0)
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

        # ② 报告设置
        card = self._card(self.settings, self.tr("grp_report"))
        row = tk.Frame(card, bg="white")
        row.pack(fill="x", pady=(0, 6))
        tk.Label(row, text=self.tr("mode_label"), bg="white", fg="#4B5563", width=11,
                 anchor="w", font=(self.font_family, 10)).pack(side="left")
        ttk.Radiobutton(row, text=self.tr("mode_single"), value="single",
                        variable=self.var_mode).pack(side="left", padx=(0, 16))
        ttk.Radiobutton(row, text=self.tr("mode_per_sn"), value="per_sn",
                        variable=self.var_mode).pack(side="left")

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
        self.btn_start = tk.Button(
            actions, text=self.tr("start"), command=self._primary,
            bg=ACCENT, fg="white", activebackground=ACCENT_DARK, activeforeground="white",
            relief="flat", bd=0, cursor="hand2", padx=26, pady=9,
            font=(self.font_family, 11, "bold"),
        )
        self.btn_start.pack(side="left")
        ttk.Button(actions, text=self.tr("open_out"), command=self.open_output).pack(side="left", padx=(10, 0))
        ttk.Button(actions, text=self.tr("help"), command=self.show_help).pack(side="left", padx=(6, 0))
        ttk.Button(actions, text=self.tr("reset"), command=self.reset_defaults).pack(side="left", padx=(6, 0))

        self.progress = ttk.Progressbar(self.bottom, mode="determinate", maximum=100,
                                        style="Blue.Horizontal.TProgressbar")
        self.progress.pack(fill="x", pady=(2, 4))
        tk.Label(self.bottom, textvariable=self.var_status, bg=BG, fg="#374151",
                 font=(self.font_family, 9), anchor="w").pack(fill="x", pady=(0, 8))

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
            ("output", self.var_output, False),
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
        cfg["mode"] = "per_sn" if self.var_mode.get() == "per_sn" else "single"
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
        cfg["_last_photo"] = self.var_photo.get().strip()
        cfg["_last_output"] = self.var_output.get().strip()
        cfg["_last_excel"] = self.var_excel.get().strip()
        cfg["_template_path"] = self.var_template.get().strip()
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
        out = cfg.get("_last_output") or str(default_output())
        if not out:
            out = str(default_output())
        if not Path(out).suffix:
            out += ".pptx"
            self.var_output.set(out)
        template = cfg.get("_template_path") or ""
        if not template or not Path(template).exists():
            template = str(find_template(cfg.get("template", "背景.pptx")))
        if not Path(template).exists():
            messagebox.showerror(APP_TITLE, self.tr("err_template", path=template))
            return
        tpl = Path(template)
        self.var_template.set(str(tpl))
        cfg["template"] = tpl.name if tpl.parent in (app_dir(), bundled_dir()) else str(tpl)
        try:
            Path(out).parent.mkdir(parents=True, exist_ok=True)
        except Exception:
            pass
        self.cfg = cfg
        try:
            save_user_config(cfg, self.config_file)
        except Exception:
            pass

        self.running = True
        self.cancel_evt.clear()
        self._done_state = False
        self._last_file = ""
        self.results = []
        self._status_pct = 0
        self.progress.configure(mode="determinate", value=0)
        self.var_status.set(self.tr("running"))
        self.btn_start.configure(text=self.tr("cancel"), state="normal", bg="#B45309")
        self._log_clear()
        self._append_log("▶ %s" % photo)
        if cfg.get("_last_excel"):
            self._append_log("  %s: %s" % (self.tr("log_excel_label"), cfg.get("_last_excel")))
        self._append_log("  %s: %s" % (self.tr("log_output_label"), out))
        threading.Thread(target=self._work, args=(photo, cfg.get("_last_excel") or "", out, cfg), daemon=True).start()

    def _work(self, photo, excel, out, cfg):
        def progress(msg, pct=None):
            if self.cancel_evt.is_set():
                raise RuntimeError(self.tr("cancelled"))
            self.queue.put(("progress", (str(msg), pct)))

        try:
            data = pipeline.load_records(photo, excel, cfg)
            records = data.get("records", []) if isinstance(data, dict) else list(data)
            if not records:
                raise RuntimeError(self.tr("scan_none"))
            if isinstance(data, dict):
                book = data.get("book")
                for w in getattr(book, "warnings", []) or []:
                    self.queue.put(("log", "⚠ " + str(w)))
                stats = data.get("stats") or {}
                if excel and stats.get("matched") is not None:
                    self.queue.put(("log", self.tr(
                        "match_stats", matched=stats.get("matched", 0),
                        missed=stats.get("missed", 0))))
            self.queue.put(("progress", (self.tr("loaded", n=len(records)), 15)))
            results = pipeline.generate(records, cfg, out, progress=progress)
            summary = pipeline.summarize(records, results)
            self.queue.put(("done", (results, summary)))
        except Exception as exc:
            if self.cancel_evt.is_set():
                self.queue.put(("cancelled", None))
                return
            if cfg.get("verbose"):
                traceback.print_exc()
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
                elif kind == "done":
                    self._on_done(payload[0], payload[1])
                elif kind == "cancelled":
                    self._on_cancelled()
                elif kind == "error":
                    self._on_error(str(payload))
        except queue.Empty:
            pass
        self.root.after(120, self._poll)

    def _rows_text(self, results):
        names = []
        for item in results:
            f = item.get("file") or ""
            names.append(Path(f).name if f else "")
        return ", ".join(n for n in names if n)

    def _on_done(self, results, summary):
        self.running = False
        self.results = results
        self._done_state = True
        for item in results:
            if item.get("file"):
                self._last_file = str(item["file"])
                break
        self.btn_start.configure(state="normal", bg=ACCENT, text=self.tr("open_report"))
        try:
            self.progress.configure(value=100)
        except Exception:
            pass
        text = self.tr("done", pages=summary.get("pages", 0), photos=summary.get("photos", 0), sns=summary.get("sns", 0))
        self.var_status.set(text)
        self._append_log("✅ " + text)
        self._append_log("   %s" % self._rows_text(results))
        if summary.get("failures"):
            self._append_log("   ⚠ " + self.tr("partial", n=len(summary["failures"])))
        if self.var_open.get():
            self._open_last()
        requested = self.var_output.get().strip()
        if requested:
            self.cfg["_last_output"] = requested
        else:
            for item in results:
                if item.get("file"):
                    self.cfg["_last_output"] = item["file"]
                    break
        try:
            save_user_config(self.cfg, self.config_file)
        except Exception:
            pass

    def _on_error(self, msg):
        self.running = False
        self.cancel_evt.clear()
        self.btn_start.configure(state="normal", bg=ACCENT, text=self.tr("start"))
        self.var_status.set(self.tr("failed", msg=msg))
        self._append_log("❌ " + msg)
        messagebox.showerror(APP_TITLE, msg)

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
        if self._done_state and self._last_file and Path(self._last_file).exists():
            self._open_last()
            return
        self.start()

    def _on_cancelled(self):
        self.running = False
        self.cancel_evt.clear()
        self.btn_start.configure(state="normal", bg=ACCENT, text=self.tr("start"))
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
        self.var_caption.set(True)
        self.var_compress.set(True)
        self.var_mode.set("single")
        self.var_report_lang.set("en")
        self.var_excel.set("")
        self.var_output.set(str(default_output()))
        self.var_template.set(str(find_template(self.cfg.get("template", "背景.pptx"))))
        try:
            self._pp_combo.current(2)
            self._report_combo.current(0)
        except Exception:
            pass
        self.var_status.set(self.tr("ready"))

    # ---------------- 日志 ----------------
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
            cfg = self._collect()
            cfg["win_geometry"] = self.root.geometry()
            save_user_config(cfg, self.config_file)
        except Exception:
            pass
        self.root.destroy()


def main(argv=None) -> int:
    args = build_parser().parse_args(argv)
    if args.cli:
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
