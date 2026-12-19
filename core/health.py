# -*- coding: utf-8 -*-
"""导入前预检与数据体检：把坏图、重复 SN、记录表问题、模板/输出问题
汇总成结构化 issues，并输出人类可读的问题清单。"""
from __future__ import annotations

import os
from pathlib import Path
from typing import Dict, List

from . import template as template_mod
from .config import sanitize_name

ISSUE_TEXT = {
    "zh": {
        "photo_root_missing": "照片文件夹不存在：{path}",
        "bad_image": "照片无法读取或已损坏：{path}{sn_part}（{detail}）",
        "heif_unsupported": "HEIC 照片无法解码（缺少 HEIC 支持）：{path}",
        "no_valid_photos": "该 SN 文件夹里没有有效照片：{path}",
        "duplicate_sn": "重复 SN 已合并：SN={sn}，目录：{path}（另一处：{other}）",
        "sn_conflict": "同一 SN 的型号/测试项目不一致：SN={sn}，目录：{path}（另一处：{other}）",
        "empty_folder": "空文件夹（可能漏放照片）：{path}",
        "no_photos": "照片文件夹里没有找到图片：{path}",
        "excel_missing": "记录表不存在，将不使用记录表：{path}",
        "excel_read": "记录表读取警告：{detail}",
        "excel_no_sn": "记录表里没有可用的 SN 明细行：{path}",
        "excel_missing_columns": "记录表工作表 {path} 缺少字段：{detail}",
        "excel_duplicate_sn": "记录表第 {row} 行的 SN 重复：{sn}（保留先出现的行）",
        "excel_empty_sn_row": "记录表第 {row} 行有数据但 SN 为空",
        "excel_unmatched": "记录表里有 {n} 个 SN 没有对应照片目录（其余照片 SN 仍会生成报告）",
        "excel_row_unmatched": "照片 SN 未在记录表中找到，将使用默认信息：{sn}",
        "excel_unmatched_photos": "{n} 个照片 SN 未在记录表中找到，将使用默认信息",
        "template_missing": "PPT 模板不存在：{path}",
        "template_invalid": "PPT 模板检查未通过：{detail}",
        "style_invalid": "模板配置项有误：{detail}",
        "logo_missing": "Logo 文件不存在：{path}",
        "output_locked": "输出文件正被占用或没有写入权限：{path}。请关闭 PowerPoint 后重试，或重新选择输出路径。",
        "output_dir": "输出目录无法创建或没有写入权限：{path}",
        "no_records": "没有可用照片，无法生成报告",
    },
    "en": {
        "photo_root_missing": "Photo folder not found: {path}",
        "bad_image": "Photo cannot be read or is corrupted: {path}{sn_part} ({detail})",
        "heif_unsupported": "HEIC photo cannot be decoded (HEIC support missing): {path}",
        "no_valid_photos": "No valid photos in this SN folder: {path}",
        "duplicate_sn": "Duplicate SN merged: SN={sn}, folder: {path} (also in {other})",
        "sn_conflict": "Same SN has conflicting model/project: SN={sn}, folder: {path} (also {other})",
        "empty_folder": "Empty folder (photos may be missing): {path}",
        "no_photos": "No images found in the photo folder: {path}",
        "excel_missing": "Record sheet not found; continuing without it: {path}",
        "excel_read": "Record sheet warning: {detail}",
        "excel_no_sn": "Record sheet has no usable SN rows: {path}",
        "excel_missing_columns": "Sheet {path} is missing columns: {detail}",
        "excel_duplicate_sn": "Duplicate SN on record-sheet row {row}: {sn} (first row kept)",
        "excel_empty_sn_row": "Record-sheet row {row} has data but SN is empty",
        "excel_unmatched": "{n} SN(s) in the record sheet have no photo folder (other SNs still generated)",
        "excel_row_unmatched": "Photo SN not found in the record sheet; default info used: {sn}",
        "excel_unmatched_photos": "{n} photo SN(s) not found in the record sheet; default info used",
        "template_missing": "PPT template not found: {path}",
        "template_invalid": "PPT template check failed: {detail}",
        "style_invalid": "Invalid template style setting: {detail}",
        "logo_missing": "Logo file not found: {path}",
        "output_locked": "Output file is open/locked or not writable: {path}. Close PowerPoint and retry, or choose another output path.",
        "output_dir": "Output folder cannot be created or is not writable: {path}",
        "no_records": "No usable photos; the report cannot be generated",
    },
    "vi": {
        "photo_root_missing": "Không tìm thấy thư mục ảnh: {path}",
        "bad_image": "Ảnh không đọc được hoặc bị lỗi: {path}{sn_part} ({detail})",
        "heif_unsupported": "Không giải mã được ảnh HEIC (thiếu hỗ trợ HEIC): {path}",
        "no_valid_photos": "Thư mục SN không có ảnh hợp lệ: {path}",
        "duplicate_sn": "SN trùng đã được gộp: SN={sn}, thư mục: {path} (nơi khác: {other})",
        "sn_conflict": "Cùng SN nhưng model/dự án khác nhau: SN={sn}, thư mục: {path} (nơi khác: {other})",
        "empty_folder": "Thư mục trống (có thể thiếu ảnh): {path}",
        "no_photos": "Không tìm thấy ảnh trong thư mục: {path}",
        "excel_missing": "Không tìm thấy bảng ghi chép; tiếp tục không dùng bảng: {path}",
        "excel_read": "Cảnh báo bảng ghi chép: {detail}",
        "excel_no_sn": "Bảng ghi chép không có dòng SN khả dụng: {path}",
        "excel_missing_columns": "Trang tính {path} thiếu cột: {detail}",
        "excel_duplicate_sn": "SN trùng ở dòng {row} của bảng: {sn} (giữ dòng đầu)",
        "excel_empty_sn_row": "Dòng {row} có dữ liệu nhưng thiếu SN",
        "excel_unmatched": "Có {n} SN trong bảng không có thư mục ảnh (các SN khác vẫn được tạo)",
        "excel_row_unmatched": "Không thấy SN ảnh trong bảng; dùng thông tin mặc định: {sn}",
        "excel_unmatched_photos": "{n} SN ảnh không có trong bảng; dùng thông tin mặc định",
        "template_missing": "Không tìm thấy mẫu PPT: {path}",
        "template_invalid": "Kiểm tra mẫu PPT thất bại: {detail}",
        "style_invalid": "Cấu hình mẫu không hợp lệ: {detail}",
        "logo_missing": "Không tìm thấy tệp logo: {path}",
        "output_locked": "Tệp đầu ra đang mở/bị khóa hoặc không ghi được: {path}. Hãy đóng PowerPoint rồi thử lại, hoặc chọn đường dẫn khác.",
        "output_dir": "Không tạo được hoặc không ghi được thư mục đầu ra: {path}",
        "no_records": "Không có ảnh khả dụng; không thể tạo báo cáo",
    },
}


def issue_text(lang: str, issue: Dict) -> str:
    table = ISSUE_TEXT.get(lang, ISSUE_TEXT["zh"])
    tpl = table.get(issue.get("code", ""), issue.get("message", ""))
    data = dict(issue)
    sn = issue.get("sn")
    data["sn_part"] = (" [SN %s]" % sn) if sn else ""
    try:
        return tpl.format(**data)
    except Exception:
        return tpl


def _add(issues: List[Dict], code: str, severity: str, **kw) -> None:
    item = {"code": code, "severity": severity}
    item.update(kw)
    issues.append(item)


def check_output(out_path, cfg: Dict) -> List[Dict]:
    """检查输出文件/目录是否可写；被 PowerPoint 占用时给出明确提示。"""
    issues: List[Dict] = []
    out = Path(str(out_path))
    try:
        out.parent.mkdir(parents=True, exist_ok=True)
    except OSError:
        _add(issues, "output_dir", "error", path=str(out.parent))
        return issues
    if out.exists():
        if out.is_dir():
            _add(issues, "output_dir", "error", path=str(out))
            return issues
        try:
            with open(out, "r+b"):
                pass
        except PermissionError:
            _add(issues, "output_locked", "error", path=str(out))
        except OSError:
            _add(issues, "output_locked", "error", path=str(out))
    else:
        probe = out.parent / (".write_test_%d" % os.getpid())
        try:
            probe.write_bytes(b"")
            probe.unlink()
        except OSError:
            _add(issues, "output_dir", "error", path=str(out.parent))
        finally:
            try:
                probe.unlink(missing_ok=True)
            except OSError:
                pass
    return issues


def assess(issues: List[Dict], records: List, book, stats: Dict, *,
           photo_root, excel_path, cfg: Dict, template_path, out_path) -> Dict:
    """在 scan_photos 产生的 issues 基础上，补充记录表、模板、输出与数据完整性检查。"""
    lang = cfg.get("ui_lang", "zh")
    # ---- 记录表 ----
    if excel_path:
        ep = Path(str(excel_path))
        if not ep.exists():
            _add(issues, "excel_missing", "warning", path=str(ep))
        elif book is not None:
            for w in getattr(book, "warnings", []) or []:
                _add(issues, "excel_read", "warning", detail=str(w))
            if getattr(book, "sn_rows", None) is not None and not book.sn_rows:
                _add(issues, "excel_no_sn", "warning", path=str(ep))
            for sheet, missing in getattr(book, "header_issues", []) or []:
                _add(issues, "excel_missing_columns", "warning",
                     path=sheet, detail=", ".join(missing))
            for row_no, sn in getattr(book, "duplicate_sns", []) or []:
                _add(issues, "excel_duplicate_sn", "warning", row=row_no, sn=sn)
            for row_no in getattr(book, "empty_sn_rows", []) or []:
                _add(issues, "excel_empty_sn_row", "warning", row=row_no)
            # 记录表里存在但照片目录里没有的 SN 数量
            try:
                from .excel_meta import norm_sn, _match_key
                photo_keys = {norm_sn(r.sn) for r in records}
                unmatched = 0
                for key in getattr(book, "sn_rows", {}) or {}:
                    hit = any(_match_key(photo_keys, k)[0] for k in (key,))
                    if not hit:
                        unmatched += 1
                if unmatched:
                    _add(issues, "excel_unmatched", "warning", n=unmatched)
            except Exception:
                pass
            if stats and stats.get("missed", 0) and book.sn_rows:
                _add(issues, "excel_unmatched_photos", "warning",
                     n=stats.get("missed", 0))
    # ---- 模板 / 样式 ----
    tpl_res = template_mod.validate_all(cfg, template_path)
    tpl_exists = bool(template_path) and Path(str(template_path)).exists()
    for err in tpl_res.get("errors") or []:
        code = "template_invalid" if tpl_exists else "template_missing"
        _add(issues, code, "error",
             path=str(template_path), detail=err)
    for warn in tpl_res.get("warnings") or []:
        _add(issues, "template_invalid", "warning", detail=warn)
    for chk in tpl_res.get("style_errors") or []:
        _add(issues, "style_invalid", "error",
             detail="%s: %s" % (chk.get("label"), chk.get("detail")))
    if (cfg.get("logo_path") or "").strip():
        lp = Path(str(cfg["logo_path"]))
        if not lp.exists():
            _add(issues, "logo_missing", "error", path=str(lp))
    # ---- 输出 ----
    if out_path:
        issues.extend(check_output(out_path, cfg))
    # ---- 致命性 & 汇总 ----
    if not records:
        _add(issues, "no_records", "error")
    fatal_codes = {"photo_root_missing", "no_records", "output_locked", "output_dir",
                   "template_missing", "template_invalid"}
    fatal = any(i.get("severity") == "error" and i.get("code") in fatal_codes
                for i in issues)
    if not tpl_res.get("ok") and not records:
        fatal = True
    errors = [i for i in issues if i.get("severity") == "error"]
    warnings = [i for i in issues if i.get("severity") == "warning"]
    failed_photos = [i for i in issues
                     if i.get("code") in ("bad_image", "heif_unsupported")
                     and i.get("path")]
    return {
        "issues": issues,
        "errors": len(errors),
        "warnings": len(warnings),
        "fatal": fatal,
        "failed_photos": [i["path"] for i in failed_photos],
        "template": tpl_res,
        "lang": lang,
    }


def write_issue_report(path, issues: List[Dict], lang: str = "zh",
                       failures: List = None, summary: Dict = None) -> str:
    """把问题清单写成 UTF-8 文本，返回文件路径。"""
    p = Path(str(path))
    try:
        p.parent.mkdir(parents=True, exist_ok=True)
    except OSError:
        return ""
    lines = []
    title = {"zh": "拆机报告生成器 · 预检与问题清单",
             "en": "Teardown Report Generator · Preflight & Issue List",
             "vi": "Trình tạo báo cáo tháo rời · Danh sách kiểm tra & vấn đề"}.get(lang, "")
    lines.append(title)
    if summary:
        lines.append("pages=%s photos=%s sns=%s files=%s" % (
            summary.get("pages", 0), summary.get("photos", 0),
            summary.get("sns", 0), len(summary.get("files", []) or [])))
    lines.append("")
    errors = [i for i in issues if i.get("severity") == "error"]
    warnings = [i for i in issues if i.get("severity") == "warning"]
    if errors:
        lines.append("【错误 / Errors】")
        for i in errors:
            lines.append("- [%s] %s" % (i.get("code", ""), issue_text(lang, i)))
        lines.append("")
    if warnings:
        lines.append("【警告 / Warnings】")
        for i in warnings:
            lines.append("- [%s] %s" % (i.get("code", ""), issue_text(lang, i)))
        lines.append("")
    if failures:
        lines.append("【生成阶段失败照片 / Failed photos】")
        for f in failures:
            if isinstance(f, dict):
                lines.append("- %s%s: %s" % (
                    f.get("path", ""), (" [SN %s]" % f.get("sn")) if f.get("sn") else "",
                    f.get("error", f.get("message", ""))))
            else:
                lines.append("- %s" % f)
        lines.append("")
    if not errors and not warnings and not failures:
        lines.append({"zh": "未发现问题。", "en": "No issues found.",
                      "vi": "Không phát hiện vấn đề."}.get(lang, "No issues found."))
    try:
        p.write_text("\n".join(lines), encoding="utf-8")
    except OSError:
        return ""
    return str(p)


def issues_filename(out_path) -> Path:
    out = Path(str(out_path))
    stem = sanitize_name(out.stem or "report")
    return out.parent / (stem + "_issues.txt")
