# -*- coding: utf-8 -*-
"""生成流程：读记录表 → 合并元数据 → 编号 → 渲染 PPT（合并 / 每 SN 一份）。"""
from __future__ import annotations

import datetime
from pathlib import Path
from typing import Callable, Dict, List

from . import excel_meta
from .config import format_report_no, sanitize_name
from .render import ReportBuilder


def assign_report_numbers(records, cfg, seq_start: int = 1):
    rule = cfg.get("report_rule") or "TR-{yyyymmdd}-{seq:03d}"
    seq = max(1, int(seq_start or 1))
    for rec in records:
        if not rec.meta.get("report_no"):
            rec.meta["report_no"] = format_report_no(rule, seq, rec,
                                                     rec.meta.get("customer", ""))
            seq += 1
    return seq


def build_one(records, cfg, out_path, progress=None) -> Dict:
    builder = ReportBuilder(cfg, cfg["_template_path"])
    try:
        stats = builder.build(records, str(out_path), progress)
    finally:
        builder.cleanup()
    stats["file"] = str(out_path)
    stats["size"] = Path(out_path).stat().st_size if Path(out_path).exists() else 0
    return stats


def generate(records, cfg, out_path, progress: Callable[[str, int], None] = None,
             mode=None) -> List[Dict]:
    out_path = Path(out_path)
    if not out_path.suffix:
        out_path = out_path.with_suffix(".pptx")
    mode = mode or cfg.get("mode", "single")
    seq_start = int(cfg.get("seq_start", 1) or 1)
    results: List[Dict] = []
    if mode == "per_sn":
        # 每个 SN 一份：在输出文件旁建立同名文件夹，避免多份文件散落
        out_dir = Path(out_path).parent / sanitize_name(Path(out_path).stem)
        out_dir.mkdir(parents=True, exist_ok=True)
        base = sanitize_name(records[0].project
                             or records[0].product or "teardown") if records else "teardown"
        seq = seq_start
        used = set()
        for rec in records:
            if not rec.meta.get("report_no"):
                rec.meta["report_no"] = format_report_no(
                    cfg.get("report_rule"), seq, rec, rec.meta.get("customer", ""))
                seq += 1
            name = "%s_%s.pptx" % (sanitize_name(base), sanitize_name(rec.sn))
            stem = name[:-5]
            n = 2
            while name.lower() in used:
                name = "%s_%d.pptx" % (stem, n)
                n += 1
            used.add(name.lower())
            target = out_dir / name
            results.append(build_one([rec], cfg, target, progress))
    else:
        # 合并模式：整份报告共用一个编号（记录表已给出的保留）
        number = format_report_no(cfg.get("report_rule"), seq_start,
                                  records[0] if records else None,
                                  (records[0].meta.get("customer", "") if records else ""))
        for rec in records:
            if not rec.meta.get("report_no"):
                rec.meta["report_no"] = number
        results.append(build_one(records, cfg, Path(out_path), progress))
    return results


def load_records(photo_root, excel_path, cfg) -> Dict:
    from .photos import scan_photos

    records = scan_photos(photo_root)
    book = excel_meta.MetaBook()
    stats = {"matched": 0, "missed": 0, "bom": 0, "notes": 0}
    if excel_path:
        book = excel_meta.read_meta_file(excel_path, cfg.get("ui_lang", "zh"))
        stats = excel_meta.apply_meta(records, book, cfg)
    else:
        for rec in records:
            if cfg.get("customer"):
                rec.meta.setdefault("customer", cfg["customer"])
            if cfg.get("tester"):
                rec.meta.setdefault("tester", cfg["tester"])
    # 没有记录表时，也用照片 EXIF 拍摄日期补上测试日期
    for rec in records:
        if not rec.meta.get("test_date"):
            for ph in rec.photos:
                if getattr(ph, "taken", ""):
                    rec.meta["test_date"] = ph.taken
                    break
    return {"records": records, "book": book, "stats": stats}


def summarize(records, results) -> Dict:
    return {
        "sns": len(records),
        "photos": sum(len(r.photos) for r in records),
        "pages": sum(r.get("pages", 0) for r in results),
        "files": [r.get("file") for r in results],
        "failures": [f for r in results for f in r.get("failures", [])],
        "saved_bytes": sum(r.get("saved_bytes", 0) for r in results),
        "bytes": sum(r.get("size", 0) for r in results),
    }
