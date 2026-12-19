# -*- coding: utf-8 -*-
"""生成流程：读记录表 → 预检 → 编号 → 渲染 PPT。
支持合并、每个 SN、每个测试项目 / 客户 / 日期 / 批次一份。"""
from __future__ import annotations

import datetime
from pathlib import Path
from typing import Callable, Dict, List, Tuple

from . import excel_meta, health
from .config import VERSION, find_template, format_report_no, sanitize_name
from .render import ReportBuilder


class OutputLockedError(RuntimeError):
    """输出文件被占用/不可写。"""


_GROUP_LABEL_DEFAULT = {
    "zh": {"project": "未指定项目", "customer": "未指定客户",
           "date": "未指定日期", "batch": "未指定批次"},
    "en": {"project": "Unspecified_Project", "customer": "Unspecified_Customer",
           "date": "Unspecified_Date", "batch": "Unspecified_Batch"},
    "vi": {"project": "Du_an_khong_xac_dinh", "customer": "Khach_hang_khong_xac_dinh",
           "date": "Ngay_khong_xac_dinh", "batch": "Lo_khong_xac_dinh"},
}


def normalize_group_by(value) -> str:
    v = str(value or "single").strip().lower().replace("-", "_")
    aliases = {
        "per_sn": "sn", "sn": "sn",
        "per_project": "project", "project": "project", "test_project": "project",
        "per_customer": "customer", "customer": "customer",
        "per_date": "date", "date": "date",
        "per_batch": "batch", "batch": "batch",
        "single": "single", "": "single",
    }
    return aliases.get(v, "single")


def assign_report_numbers(records, cfg, seq_start: int = 1):
    rule = cfg.get("report_rule") or "TR-{yyyymmdd}-{seq:03d}"
    seq = max(1, int(seq_start or 1))
    for rec in records:
        if not rec.meta.get("report_no"):
            rec.meta["report_no"] = format_report_no(rule, seq, rec,
                                                     rec.meta.get("customer", ""))
            seq += 1
    return seq


def _group_value(rec, kind: str, cfg: Dict) -> str:
    if kind == "project":
        return str(rec.meta.get("project") or rec.project or "").strip()
    if kind == "customer":
        return str(rec.meta.get("customer") or cfg.get("customer") or "").strip()
    if kind == "date":
        return str(rec.meta.get("test_date") or "").strip()
    if kind == "batch":
        return str(rec.meta.get("batch") or "").strip()
    return ""


def group_records(records, cfg: Dict) -> List[Tuple[str, List]]:
    """按 group_by 分组，保持记录原有顺序；返回 [(组显示名, [记录...]), ...]。"""
    kind = normalize_group_by(cfg.get("group_by") or cfg.get("mode"))
    if kind == "single":
        return [("", list(records))]
    if kind == "sn":
        return [(r.sn, [r]) for r in records]
    lang = cfg.get("ui_lang", "zh")
    default_label = _GROUP_LABEL_DEFAULT.get(lang, _GROUP_LABEL_DEFAULT["zh"]).get(kind, "")
    grouped: Dict[str, Tuple[str, List]] = {}
    order: List[str] = []
    for rec in records:
        val = _group_value(rec, kind, cfg)
        key = val.casefold() if val else "__none__"
        if key not in grouped:
            grouped[key] = (val or default_label, [])
            order.append(key)
        if val and not grouped[key][0]:
            grouped[key] = (val, grouped[key][1])
        grouped[key][1].append(rec)
    return [grouped[k] for k in order]


def _assert_output_writable(out_path, cfg: Dict) -> None:
    issues = health.check_output(out_path, cfg)
    fatal = [i for i in issues if i.get("severity") == "error"]
    if fatal:
        msg = health.issue_text(cfg.get("ui_lang", "zh"), fatal[0])
        raise OutputLockedError(msg)


def _ensure_template_path(cfg: Dict) -> Dict:
    tp = str(cfg.get("_template_path") or cfg.get("template_path") or "")
    if not tp or not Path(tp).exists():
        tp = str(find_template(cfg.get("template", "背景.pptx")))
    cfg["_template_path"] = tp
    return cfg


def build_one(records, cfg, out_path, progress=None, issues=None) -> Dict:
    out_path = Path(out_path)
    cfg = dict(cfg)
    cfg["_version"] = VERSION
    _ensure_template_path(cfg)
    _assert_output_writable(out_path, cfg)
    builder = ReportBuilder(cfg, cfg["_template_path"])
    try:
        try:
            stats = builder.build(records, str(out_path), progress, issues=issues)
        except PermissionError as exc:
            raise OutputLockedError(
                health.issue_text(cfg.get("ui_lang", "zh"),
                                  {"code": "output_locked", "path": str(out_path)})) from exc
    finally:
        builder.cleanup()
    stats["file"] = str(out_path)
    stats["size"] = Path(out_path).stat().st_size if Path(out_path).exists() else 0
    stats["cache_hits"] = getattr(builder.preparer, "cache_hits", 0)
    stats["prepared"] = getattr(builder.preparer, "prepared", 0)
    stats["failed_photos"] = getattr(builder, "failed_photos", [])
    return stats


def generate(records, cfg, out_path, progress: Callable[[str, int], None] = None,
             mode=None, issues=None) -> List[Dict]:
    out_path = Path(out_path)
    if not out_path.suffix:
        out_path = out_path.with_suffix(".pptx")
    cfg = dict(cfg)
    cfg["_version"] = VERSION
    _ensure_template_path(cfg)
    group_by = normalize_group_by(mode or cfg.get("group_by") or cfg.get("mode"))
    if not mode and group_by == "single" and normalize_group_by(cfg.get("mode")) == "sn":
        group_by = "sn"
    cfg["group_by"] = group_by
    seq_start = int(cfg.get("seq_start", 1) or 1)
    results: List[Dict] = []
    if group_by == "single":
        records = list(records)
        number = format_report_no(cfg.get("report_rule"), seq_start,
                                  records[0] if records else None,
                                  (records[0].meta.get("customer", "") if records else ""))
        for rec in records:
            if not rec.meta.get("report_no"):
                rec.meta["report_no"] = number
        stats = build_one(records, cfg, out_path, progress, issues=issues)
        stats["group"] = ""
        stats["group_by"] = "single"
        stats["sn_list"] = [r.sn for r in records]
        results.append(stats)
        return results

    out_dir = out_path.parent / sanitize_name(out_path.stem)
    out_dir.mkdir(parents=True, exist_ok=True)
    used = set()
    seq = seq_start
    for label, group in group_records(records, cfg):
        for rec in group:
            if not rec.meta.get("report_no"):
                rec.meta["report_no"] = format_report_no(
                    cfg.get("report_rule"), seq, rec,
                    rec.meta.get("customer", ""))
            seq += 1
        if group_by == "sn":
            rec = group[0]
            base = sanitize_name(rec.meta.get("project") or rec.project
                                 or rec.meta.get("product") or rec.product or "teardown")
            stem = "%s_%s" % (base, sanitize_name(rec.sn))
        elif group_by == "project":
            stem = sanitize_name(label)
        elif group_by == "customer":
            stem = "Customer_%s" % sanitize_name(label)
        elif group_by == "date":
            stem = "Date_%s" % sanitize_name(label)
        elif group_by == "batch":
            stem = "Batch_%s" % sanitize_name(label)
        else:
            stem = sanitize_name(label) or "report"
        name = stem + ".pptx"
        n = 2
        while name.lower() in used:
            name = "%s_%d.pptx" % (stem, n)
            n += 1
        used.add(name.lower())
        target = out_dir / name
        stats = build_one(group, cfg, target, progress, issues=issues)
        stats["group"] = label
        stats["group_by"] = group_by
        stats["sn_list"] = [r.sn for r in group]
        results.append(stats)
    return results


def load_records(photo_root, excel_path, cfg, issues=None, progress=None) -> Dict:
    from .photos import scan_photos

    issues = issues if issues is not None else []
    records = scan_photos(photo_root, progress=progress, issues=issues)
    book = excel_meta.MetaBook()
    stats = {"matched": 0, "missed": 0, "bom": 0, "notes": 0, "ambiguous": 0}
    if excel_path:
        book = excel_meta.read_meta_file(excel_path, cfg.get("ui_lang", "zh"))
        stats = excel_meta.apply_meta(records, book, cfg)
    else:
        for rec in records:
            if cfg.get("customer"):
                rec.meta.setdefault("customer", cfg["customer"])
            if cfg.get("tester"):
                rec.meta.setdefault("tester", cfg["tester"])
    # 记录表里的测试项目也可作为记录级项目，便于按测试项目分组
    for rec in records:
        if not rec.project and rec.meta.get("project"):
            rec.project = str(rec.meta["project"])
    return {"records": records, "book": book, "stats": stats, "issues": issues}


def prepare(photo_root, excel_path, cfg: Dict, out_path, template_path,
            progress=None) -> Tuple[Dict, Dict]:
    """一次完成扫描、记录表合并、预检与问题清单数据。"""
    issues: List[Dict] = []
    data = load_records(photo_root, excel_path, cfg, issues=issues, progress=progress)
    report = health.assess(
        issues, data.get("records", []), data.get("book"), data.get("stats") or {},
        photo_root=photo_root, excel_path=excel_path, cfg=cfg,
        template_path=template_path, out_path=out_path)
    data["report"] = report
    return data, report


def summarize(records, results) -> Dict:
    pages = sum(int(r.get("pages", 0) or 0) for r in results)
    photos = sum(int(r.get("photos", 0) or 0) for r in results)
    failures = []
    cache_hits = 0
    for r in results:
        failures.extend(r.get("failures") or [])
        cache_hits += int(r.get("cache_hits", 0) or 0)
    return {
        "pages": pages,
        "photos": photos,
        "sns": sum(len(r.get("sn_list") or []) for r in results) if results else len(records),
        "files": [r.get("file") for r in results if r.get("file")],
        "failures": failures,
        "cache_hits": cache_hits,
    }
