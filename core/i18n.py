# -*- coding: utf-8 -*-
"""多语言词表：界面（中/英/越）与报告正文（英/中/越，默认英文）。"""

LANGS = [("zh", "中文"), ("en", "English"), ("vi", "Tiếng Việt")]
LANG_NAMES = dict(LANGS)


def normalize_lang(code: str) -> str:
    code = (code or "").lower()
    if code.startswith("vi"):
        return "vi"
    if code.startswith("en"):
        return "en"
    return "zh"


UI_TEXTS = {
    "zh": {
        "app_title": "拆机报告生成器",
        "lang_label": "界面语言",
        "grp_source": "① 素材与模板",
        "photo_dir": "照片目录",
        "template": "PPT 模板",
        "output": "输出文件",
        "excel_file": "记录表（可选）",
        "excel_none": "（不读取记录表）",
        "excel_hint": "支持 .xlsx / .xlsm / .csv，留空则只按文件夹与照片生成",
        "browse": "浏览…",
        "clear": "清除",
        "grp_report": "② 报告设置",
        "mode_label": "生成方式",
        "mode_single": "合并为一个 PPT",
        "mode_per_sn": "每个 SN 一份",
        "report_lang": "报告语言",
        "per_page": "每页照片上限",
        "opt_cover": "封面页",
        "opt_summary": "SN 清单页",
        "opt_info": "SN 明细页",
        "opt_bom": "BOM 页（有数据才出）",
        "opt_caption": "显示图片文件名",
        "opt_compress": "压缩大图（推荐）",
        "opt_open": "完成后打开",
        "grp_meta": "③ 报告信息（默认值，可被记录表覆盖）",
        "customer": "客户",
        "tester": "测试人",
        "report_rule": "报告编号规则",
        "rule_hint": "占位符：{date} {yyyymmdd} {yyyymm} {project} {model} {customer} {sn} {seq} {seq:03d}",
        "rule_example": "示例：TR-{project}-{yyyymmdd}-{seq:03d} → TR-ENV2-20261208-001",
        "seq_start": "起始序号",
        "grp_actions": "④ 生成",
        "start": "开始生成",
        "open_out": "打开输出目录",
        "help": "使用说明",
        "reset": "恢复默认",
        "status_ready": "就绪",
        "status_running": "正在生成…",
        "status_done": "完成",
        "status_error": "出错",
        "status_pages": "共 {n} 页",
        "log_start": "开始生成报告…",
        "log_scan": "扫描照片：{n} 个 SN，{m} 张照片",
        "log_excel": "读取记录表：{n} 行数据",
        "log_excel_none": "未选择记录表，只按目录与照片生成",
        "log_done": "完成：{pages} 页 / {photos} 张照片 / {sns} 个 SN",
        "log_saved": "已保存：{path}",
        "log_fail": "失败：{msg}",
        "log_partial": "有 {n} 张图片未能加入，已跳过",
        "log_cover": "封面",
        "log_summary": "SN 清单",
        "log_detail": "明细 {sn}",
        "log_bom": "BOM {sn}",
        "log_notes": "拆机记录 {sn}",
        "log_photos": "照片 {sn}",
        "log_save": "保存",
        "log_loaded": "已读取 {n} 个 SN",
        "warn_meta_missing": "记录表不存在：{path}",
        "warn_meta_xls": "不支持 .xls，请另存为 .xlsx 后再试：{name}",
        "warn_meta_unknown": "未知的记录表格式：{name}",
        "warn_meta_read": "读取记录表失败：{err}",
        "warn_meta_ambiguous": "记录表中有多个 SN 与 {sn} 相似，已按精确匹配处理",
        "dlg_pick_photo": "选择照片目录",
        "dlg_pick_template": "选择 PPT 模板",
        "dlg_save_ppt": "保存 PPT",
        "dlg_pick_excel": "选择记录表",
        "err_input": "请先选择照片目录。",
        "err_template": "找不到模板文件：{path}",
        "err_no_photo": "照片目录里没有找到任何图片。",
        "err_output": "输出路径不能为空。",
        "err_open_dir": "输出目录不存在：{path}",
        "err_no_layout": "模板里没有任何版式，无法生成新页面。请换一个正常的 .pptx 模板。",
        "help_title": "使用说明",
        "close": "关闭",
        "help_text": """【三步出报告】
1. 选“照片目录”：里面按 型号/测试项目/SN/照片 放图，或直接 型号/SN/照片、SN/照片。
2. 选模板（默认同目录的 背景.pptx）。
3. 点“开始生成”。

【记录表（可选）】
可填 .xlsx / .xlsm / .csv，至少一个工作表叫 SN_List（或含 SN 表头）。
列：SN、Model、Project、Project No.、P/N、Batch、Stage、Test Date、Tester、Result、Customer、Report No.、Issue。
另有 Teardown_Record（拆机记录）与 BOM（物料清单）工作表，模板见 模板/拆机报告记录模板.xlsx。
记录表里的值优先于目录名；匹配不到 SN 时照常生成，只是没有附加信息。

【报告编号】
按规则自动编号，默认 TR-{yyyymmdd}-{seq:03d}；记录表里有 Report No. 时用记录表的。
占位符：{date} {yyyymmdd} {yyyymm} {project} {model} {customer} {sn} {seq} {seq:03d}

【排版】
每页照片上限 6/9/12/16 可选，默认 12；程序按实际张数自动选格子并均分到各页。

【界面语言】
右上角可切换 中文 / English / Tiếng Việt，报告语言单独选择（默认英文）。""",
    },
    "en": {
        "app_title": "Teardown Report Generator",
        "lang_label": "Language",
        "grp_source": "1. Photos & template",
        "photo_dir": "Photo folder",
        "template": "PPT template",
        "output": "Output file",
        "excel_file": "Record sheet (optional)",
        "excel_none": "(no record sheet)",
        "excel_hint": "Supports .xlsx / .xlsm / .csv; leave empty to build from folders only",
        "browse": "Browse...",
        "clear": "Clear",
        "grp_report": "2. Report settings",
        "mode_label": "Output",
        "mode_single": "One merged PPT",
        "mode_per_sn": "One PPT per SN",
        "report_lang": "Report language",
        "per_page": "Max photos per page",
        "opt_cover": "Cover page",
        "opt_summary": "SN list page",
        "opt_info": "SN detail page",
        "opt_bom": "BOM page (only if data)",
        "opt_caption": "Show file names",
        "opt_compress": "Compress large images",
        "opt_open": "Open when done",
        "grp_meta": "3. Report info (defaults, overridden by record sheet)",
        "customer": "Customer",
        "tester": "Tester",
        "report_rule": "Report No. rule",
        "rule_hint": "Placeholders: {date} {yyyymmdd} {yyyymm} {project} {model} {customer} {sn} {seq} {seq:03d}",
        "rule_example": "e.g. TR-{project}-{yyyymmdd}-{seq:03d} -> TR-ENV2-20261208-001",
        "seq_start": "Start seq.",
        "grp_actions": "4. Generate",
        "start": "Generate",
        "open_out": "Open output folder",
        "help": "Help",
        "reset": "Reset defaults",
        "status_ready": "Ready",
        "status_running": "Generating...",
        "status_done": "Done",
        "status_error": "Error",
        "status_pages": "{n} pages",
        "log_start": "Building report...",
        "log_scan": "Scanned photos: {n} SNs, {m} photos",
        "log_excel": "Record sheet: {n} rows",
        "log_excel_none": "No record sheet; using folders and photos only",
        "log_done": "Done: {pages} pages / {photos} photos / {sns} SNs",
        "log_saved": "Saved: {path}",
        "log_fail": "Failed: {msg}",
        "log_partial": "{n} images could not be added and were skipped",
        "log_cover": "Cover",
        "log_summary": "SN list",
        "log_detail": "Detail {sn}",
        "log_bom": "BOM {sn}",
        "log_notes": "Teardown record {sn}",
        "log_photos": "Photos {sn}",
        "log_save": "Saving",
        "log_loaded": "{n} SNs loaded",
        "warn_meta_missing": "Record sheet not found: {path}",
        "warn_meta_xls": ".xls is not supported; save as .xlsx and try again: {name}",
        "warn_meta_unknown": "Unknown record sheet format: {name}",
        "warn_meta_read": "Could not read the record sheet: {err}",
        "warn_meta_ambiguous": "Several SNs in the record sheet look like {sn}; exact matching was applied",
        "dlg_pick_photo": "Choose photo folder",
        "dlg_pick_template": "Choose PPT template",
        "dlg_save_ppt": "Save PPT",
        "dlg_pick_excel": "Choose record sheet",
        "err_input": "Please choose a photo folder first.",
        "err_template": "Template not found: {path}",
        "err_no_photo": "No images found in the photo folder.",
        "err_output": "Output path is empty.",
        "err_open_dir": "Output folder does not exist: {path}",
        "err_no_layout": "The template has no slide layouts, so new pages cannot be created. Please choose a valid .pptx template.",
        "help_title": "Help",
        "close": "Close",
        "help_text": """[Three steps]
1. Pick the photo folder: Model/Project/SN/photos, or Model/SN/photos, or SN/photos.
2. Pick the template (背景.pptx next to the app by default).
3. Click Generate.

[Record sheet (optional)]
.xlsx / .xlsm / .csv with a sheet named SN_List (or any sheet containing an SN header).
Columns: SN, Model, Project, Project No., P/N, Batch, Stage, Test Date, Tester, Result, Customer, Report No., Issue.
Optional sheets: Teardown_Record and BOM. See 模板/拆机报告记录模板.xlsx.
Sheet values override folder names; unmatched SNs still generate a report without extra info.

[Report No.]
Generated from a rule, default TR-{yyyymmdd}-{seq:03d}; a Report No. in the sheet wins.
Placeholders: {date} {yyyymmdd} {yyyymm} {project} {model} {customer} {sn} {seq} {seq:03d}

[Layout]
Max photos per page: 6/9/12/16 (default 12). The grid is chosen from the actual count and split evenly across pages.

[Language]
Switch the UI language at top right; the report language is selected separately (English by default).""",
    },
    "vi": {
        "app_title": "Trình tạo báo cáo tháo rời",
        "lang_label": "Ngôn ngữ",
        "grp_source": "1. Ảnh và mẫu",
        "photo_dir": "Thư mục ảnh",
        "template": "Mẫu PPT",
        "output": "Tệp đầu ra",
        "excel_file": "Bảng ghi chép (tùy chọn)",
        "excel_none": "(không dùng bảng ghi chép)",
        "excel_hint": "Hỗ trợ .xlsx / .xlsm / .csv; để trống nếu chỉ dùng thư mục và ảnh",
        "browse": "Chọn...",
        "clear": "Xóa",
        "grp_report": "2. Cài đặt báo cáo",
        "mode_label": "Cách xuất",
        "mode_single": "Một tệp PPT gộp",
        "mode_per_sn": "Mỗi SN một tệp",
        "report_lang": "Ngôn ngữ báo cáo",
        "per_page": "Số ảnh tối đa mỗi trang",
        "opt_cover": "Trang bìa",
        "opt_summary": "Trang danh sách SN",
        "opt_info": "Trang chi tiết SN",
        "opt_bom": "Trang BOM (chỉ khi có dữ liệu)",
        "opt_caption": "Hiện tên tệp ảnh",
        "opt_compress": "Nén ảnh lớn",
        "opt_open": "Mở khi xong",
        "grp_meta": "3. Thông tin báo cáo (mặc định, bảng ghi chép có thể ghi đè)",
        "customer": "Khách hàng",
        "tester": "Người kiểm tra",
        "report_rule": "Quy tắc số báo cáo",
        "rule_hint": "Biến: {date} {yyyymmdd} {yyyymm} {project} {model} {customer} {sn} {seq} {seq:03d}",
        "rule_example": "VD: TR-{project}-{yyyymmdd}-{seq:03d} -> TR-ENV2-20261208-001",
        "seq_start": "Số bắt đầu",
        "grp_actions": "4. Tạo báo cáo",
        "start": "Bắt đầu tạo",
        "open_out": "Mở thư mục đầu ra",
        "help": "Hướng dẫn",
        "reset": "Khôi phục mặc định",
        "status_ready": "Sẵn sàng",
        "status_running": "Đang tạo...",
        "status_done": "Hoàn tất",
        "status_error": "Lỗi",
        "status_pages": "{n} trang",
        "log_start": "Bắt đầu tạo báo cáo...",
        "log_scan": "Đã quét ảnh: {n} SN, {m} ảnh",
        "log_excel": "Bảng ghi chép: {n} dòng",
        "log_excel_none": "Không có bảng ghi chép; chỉ dùng thư mục và ảnh",
        "log_done": "Xong: {pages} trang / {photos} ảnh / {sns} SN",
        "log_saved": "Đã lưu: {path}",
        "log_fail": "Thất bại: {msg}",
        "log_partial": "{n} ảnh không thêm được, đã bỏ qua",
        "log_cover": "Trang bìa",
        "log_summary": "Danh sách SN",
        "log_detail": "Chi tiết {sn}",
        "log_bom": "BOM {sn}",
        "log_notes": "Ghi chép tháo rời {sn}",
        "log_photos": "Ảnh {sn}",
        "log_save": "Đang lưu",
        "log_loaded": "Đã đọc {n} SN",
        "warn_meta_missing": "Không tìm thấy bảng ghi: {path}",
        "warn_meta_xls": "Không hỗ trợ .xls, hãy lưu thành .xlsx rồi thử lại: {name}",
        "warn_meta_unknown": "Định dạng bảng ghi không xác định: {name}",
        "warn_meta_read": "Không đọc được bảng ghi: {err}",
        "warn_meta_ambiguous": "Bảng ghi có nhiều SN giống {sn}, chỉ áp dụng khớp chính xác",
        "dlg_pick_photo": "Chọn thư mục ảnh",
        "dlg_pick_template": "Chọn mẫu PPT",
        "dlg_save_ppt": "Lưu PPT",
        "dlg_pick_excel": "Chọn bảng ghi chép",
        "err_input": "Hãy chọn thư mục ảnh trước.",
        "err_template": "Không tìm thấy mẫu: {path}",
        "err_no_photo": "Không tìm thấy ảnh nào trong thư mục.",
        "err_output": "Đường dẫn đầu ra trống.",
        "err_open_dir": "Thư mục đầu ra không tồn tại: {path}",
        "err_no_layout": "Mẫu không có bố cục trang nào nên không thể tạo trang mới. Vui lòng chọn tệp .pptx hợp lệ.",
        "help_title": "Hướng dẫn",
        "close": "Đóng",
        "help_text": """[Ba bước]
1. Chọn thư mục ảnh: Model/Project/SN/ảnh, hoặc Model/SN/ảnh, hoặc SN/ảnh.
2. Chọn mẫu (mặc định là 背景.pptx cạnh chương trình).
3. Nhấn Bắt đầu tạo.

[Bảng ghi chép (tùy chọn)]
Tệp .xlsx / .xlsm / .csv, sheet SN_List (hoặc sheet có tiêu đề SN).
Cột: SN, Model, Project, Project No., P/N, Batch, Stage, Test Date, Tester, Result, Customer, Report No., Issue.
Sheet tùy chọn: Teardown_Record và BOM. Mẫu: 模板/拆机报告记录模板.xlsx.
Giá trị trong bảng ưu tiên hơn tên thư mục.

[Số báo cáo]
Tạo theo quy tắc, mặc định TR-{yyyymmdd}-{seq:03d}; nếu bảng có Report No. thì dùng giá trị đó.
Biến: {date} {yyyymmdd} {yyyymm} {project} {model} {customer} {sn} {seq} {seq:03d}

[Bố cục]
Số ảnh tối đa mỗi trang 6/9/12/16 (mặc định 12), tự chọn lưới và chia đều các trang.

[Ngôn ngữ]
Đổi ngôn ngữ giao diện ở góc trên bên phải; ngôn ngữ báo cáo chọn riêng (mặc định tiếng Anh).""",
    },
}

REPORT_TEXTS = {
    "en": {
        "cover_title": "Teardown Report",
        "cover_subtitle": "Tear down record",
        "lbl_model": "Model",
        "lbl_project": "Project",
        "lbl_project_no": "Project No.",
        "lbl_report_no": "Report No.",
        "lbl_customer": "Customer",
        "lbl_tester": "Tester",
        "lbl_date": "Date",
        "lbl_test_date": "Test date",
        "lbl_sn_count": "SNs",
        "lbl_photo_count": "Photos",
        "lbl_pn": "P/N",
        "lbl_batch": "Batch / Lot",
        "lbl_stage": "Stage",
        "lbl_result": "Result",
        "lbl_issue": "Issue",
        "lbl_photos": "Photos",
        "lbl_folder": "Folder",
        "lbl_sn": "SN",
        "lbl_photo_range": "Image range",
        "lbl_generated_by": "Generated by Teardown Report Generator v{v}",
        "t_sn_list": "SN List",
        "t_sn_info": "SN Detail",
        "t_bom": "BOM",
        "t_notes": "Teardown Record",
        "t_issues": "Data Check",
        "th_index": "No.",
        "th_model": "Model",
        "th_project": "Project",
        "th_sn": "SN",
        "th_photos": "Photos",
        "th_result": "Result",
        "th_customer": "Customer",
        "th_report_no": "Report No.",
        "photo_title": "Teardown record for {model} {project} {sn}",
        "photos_part": "Photo {i} / {n}",
        "page_of": "{i} / {n}",
        "res_pass": "Pass",
        "res_fail": "Fail",
        "unit_sn": "SNs",
        "unit_photo": "photos",
        "preview": "Overview: {name}",
        "count_photos": "{n} photos ({p} portrait / {l} landscape)",
        "not_available": "-",
        "img_preview_failed": "Preview failed: {name}",
        "img_add_failed": "Image could not be added: {name}",
        "img_placeholder": "Image unavailable",
        "confidential": "Internal use - confidential",
    },
    "zh": {
        "cover_title": "拆机报告",
        "cover_subtitle": "拆机记录",
        "lbl_model": "产品型号",
        "lbl_project": "测试项目",
        "lbl_project_no": "项目号",
        "lbl_report_no": "报告编号",
        "lbl_customer": "客户",
        "lbl_tester": "测试人",
        "lbl_date": "日期",
        "lbl_test_date": "测试日期",
        "lbl_sn_count": "SN 数量",
        "lbl_photo_count": "照片数量",
        "lbl_pn": "P/N",
        "lbl_batch": "批次",
        "lbl_stage": "阶段",
        "lbl_result": "结论",
        "lbl_issue": "问题摘要",
        "lbl_photos": "照片",
        "lbl_folder": "文件夹",
        "lbl_sn": "SN",
        "lbl_photo_range": "图片编号",
        "lbl_generated_by": "由拆机报告生成器 v{v} 生成",
        "t_sn_list": "SN 清单",
        "t_sn_info": "SN 明细",
        "t_bom": "BOM 清单",
        "t_notes": "拆机记录",
        "t_issues": "数据体检",
        "th_index": "序号",
        "th_model": "产品型号",
        "th_project": "测试项目",
        "th_sn": "SN 码",
        "th_photos": "照片数",
        "th_result": "结论",
        "th_customer": "客户",
        "th_report_no": "报告编号",
        "photo_title": "拆机记录 {model} {project} {sn}",
        "photos_part": "照片 {i} / {n}",
        "page_of": "{i} / {n}",
        "res_pass": "通过",
        "res_fail": "不通过",
        "unit_sn": "个",
        "unit_photo": "张",
        "preview": "示意图：{name}",
        "count_photos": "{n} 张（横 {l} / 竖 {p}）",
        "not_available": "-",
        "img_preview_failed": "预览图失败：{name}",
        "img_add_failed": "图片无法添加：{name}",
        "img_placeholder": "图片无法显示",
        "confidential": "内部使用 - 保密",
    },
    "vi": {
        "cover_title": "Báo cáo tháo rời",
        "cover_subtitle": "Ghi chép tháo rời",
        "lbl_model": "Mẫu",
        "lbl_project": "Dự án",
        "lbl_project_no": "Số dự án",
        "lbl_report_no": "Số báo cáo",
        "lbl_customer": "Khách hàng",
        "lbl_tester": "Người kiểm tra",
        "lbl_date": "Ngày",
        "lbl_test_date": "Ngày kiểm tra",
        "lbl_sn_count": "Số SN",
        "lbl_photo_count": "Số ảnh",
        "lbl_pn": "P/N",
        "lbl_batch": "Lô",
        "lbl_stage": "Giai đoạn",
        "lbl_result": "Kết quả",
        "lbl_issue": "Mô tả vấn đề",
        "lbl_photos": "Ảnh",
        "lbl_folder": "Thư mục",
        "lbl_sn": "SN",
        "lbl_photo_range": "Dải ảnh",
        "lbl_generated_by": "Tạo bởi Trình tạo báo cáo tháo rời v{v}",
        "t_sn_list": "Danh sách SN",
        "t_sn_info": "Chi tiết SN",
        "t_bom": "BOM",
        "t_notes": "Ghi chép tháo rời",
        "t_issues": "Kiểm tra dữ liệu",
        "th_index": "STT",
        "th_model": "Mẫu",
        "th_project": "Dự án",
        "th_sn": "SN",
        "th_photos": "Số ảnh",
        "th_result": "Kết quả",
        "th_customer": "Khách hàng",
        "th_report_no": "Số báo cáo",
        "photo_title": "Báo cáo tháo rời {model} {project} {sn}",
        "photos_part": "Ảnh {i} / {n}",
        "page_of": "{i} / {n}",
        "res_pass": "Đạt",
        "res_fail": "Không đạt",
        "unit_sn": "SN",
        "unit_photo": "ảnh",
        "preview": "Ảnh tổng quan: {name}",
        "count_photos": "{n} ảnh (ngang {l} / dọc {p})",
        "not_available": "-",
        "img_preview_failed": "Không xem trước được: {name}",
        "img_add_failed": "Không thêm được ảnh: {name}",
        "img_placeholder": "Không hiển thị được ảnh",
        "confidential": "Nội bộ - bảo mật",
    },
}


def t(lang: str, key: str, **kw) -> str:
    table = UI_TEXTS.get(normalize_lang(lang)) or UI_TEXTS["zh"]
    text = table.get(key) or UI_TEXTS["zh"].get(key) or key
    if kw:
        try:
            return text.format(**kw)
        except (KeyError, IndexError, ValueError):
            return text
    return text


def rt(lang: str, key: str, **kw) -> str:
    table = REPORT_TEXTS.get(normalize_lang(lang)) or REPORT_TEXTS["en"]
    text = table.get(key) or REPORT_TEXTS["en"].get(key) or key
    if kw:
        try:
            return text.format(**kw)
        except (KeyError, IndexError, ValueError):
            return text
    return text


RESULT_WORDS = {
    "pass": ("pass", "pass", "pass"),
}
