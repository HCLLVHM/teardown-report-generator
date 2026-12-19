# -*- coding: utf-8 -*-
"""配置与路径：默认配置、用户配置读写、报告编号规则。"""
from __future__ import annotations

import datetime
import json
import os
import re
import sys
from pathlib import Path

VERSION = "1.4.0"
APP_TITLE = "拆机报告生成器"

IMAGE_EXTS = (".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff",
              ".webp", ".heic", ".heif")

DEFAULT_CONFIG = {
    "ui_lang": "zh",
    "report_lang": "en",
    "template": "背景.pptx",
    "output_name": "Tear_down_record_output.pptx",
    "mode": "single",
    "group_by": "single",       # single | sn | project | customer | date | batch
    "include_cover": True,
    "include_summary": True,
    "include_info": True,
    "include_bom": True,
    "include_notes": True,
    "include_issues": False,
    "summary_rows": 12,
    "bom_rows": 12,
    "notes_rows": 14,
    "show_caption": True,
    "open_after": False,
    "photos_per_page": 12,
    "layout_mode": "auto",          # auto | fixed
    "grid_cols": 4,
    "grid_rows": 3,
    "compress": True,
    "max_px": 2200,
    "jpeg_quality": 88,
    "margin_left": 0.32,
    "margin_top": 0.98,
    "margin_right": 0.32,
    "margin_bottom": 0.55,
    "gap": 0.10,
    "caption_height": 0.20,
    "caption_font": 8,
    "title_font": 18,
    "font_name": "Arial",
    "font_name_cjk": "Microsoft YaHei",
    "accent_color": "#2E6BE6",
    "text_color": "#1F2937",
    "muted_color": "#6B7280",
    "cover_title": "",
    "cover_subtitle": "",
    "header_text": "",
    "footer_text": "",
    "logo_path": "",
    "show_page_numbers": True,
    "customer": "",
    "tester": "",
    "report_rule": "TR-{yyyymmdd}-{seq:03d}",
    "seq_start": 1,
    "date_format": "%Y-%m-%d",
    "cache_enabled": True,
    "cache_dir": "",
    "last_photo": "",
    "last_excel": "",
    "last_output": "",
    "last_output_file": "",
    "template_path": "",
    "win_geometry": "",
}


def _is_compiled() -> bool:
    return "__compiled__" in globals()


def app_dir() -> Path:
    if _is_compiled():
        try:
            return Path(sys.argv[0]).resolve().parent
        except Exception:
            return Path.cwd()
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def bundled_dir() -> Path:
    base = getattr(sys, "_MEIPASS", None)
    if base:
        return Path(base)
    compiled = globals().get("__compiled__")
    contained = getattr(compiled, "containing_dir", None) if compiled else None
    if contained and Path(contained).exists():
        return Path(contained)
    return app_dir()


def find_template(name: str = "背景.pptx") -> Path:
    for base in (app_dir(), bundled_dir(), Path(__file__).resolve().parent.parent, Path.cwd()):
        p = base / name
        if p.exists():
            return p
    return app_dir() / name


def config_path() -> Path:
    return app_dir() / "config.user.json"


def merge_config(base: dict, extra: dict) -> dict:
    out = dict(base)
    for k, v in (extra or {}).items():
        if k in out and isinstance(out[k], dict) and isinstance(v, dict):
            out[k] = merge_config(out[k], v)
        else:
            out[k] = v
    return out


def load_config(path=None) -> dict:
    cfg = dict(DEFAULT_CONFIG)
    p = Path(path) if path else config_path()
    if p.exists():
        try:
            loaded = json.loads(p.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                # 兼容 1.3 及更早版本：路径类键以前带下划线，不会写盘
                for old, new in (("_last_photo", "last_photo"),
                                 ("_last_excel", "last_excel"),
                                 ("_last_output", "last_output"),
                                 ("_template_path", "template_path")):
                    if loaded.get(old) and not loaded.get(new):
                        loaded[new] = loaded[old]
                if "group_by" not in loaded and loaded.get("mode") == "per_sn":
                    loaded["group_by"] = "sn"
                cfg = merge_config(cfg, loaded)
        except (OSError, ValueError, TypeError):
            pass
    return cfg


def save_user_config(cfg: dict, path=None) -> bool:
    """原子写入用户配置；成功返回 True（失败不抛异常，由调用方决定是否提示）。"""
    p = Path(path) if path else config_path()
    keep = {k: v for k, v in cfg.items() if not k.startswith("_")}
    tmp = p.with_name(p.name + ".tmp")
    try:
        p.parent.mkdir(parents=True, exist_ok=True)
        tmp.write_text(json.dumps(keep, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(tmp, p)
        return True
    except OSError:
        try:
            tmp.unlink(missing_ok=True)
        except OSError:
            pass
        return False


def sanitize_name(name: str) -> str:
    name = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", str(name))
    name = re.sub(r"\s+", "_", name).strip(" ._")
    return name or "report"


# --------------------------------------------------------------------------
# 报告编号规则
# --------------------------------------------------------------------------
def _today() -> datetime.date:
    return datetime.date.today()


def format_report_no(rule: str, seq: int, record, customer: str = "",
                     today: datetime.date = None) -> str:
    """按规则生成报告编号，支持 {date} {yyyymmdd} {yyyymm} {project} {model}
    {customer} {sn} {seq} {seq:03d} {seq:02d}。"""
    today = today or _today()
    values = {
        "date": today.strftime("%Y-%m-%d"),
        "yyyymmdd": today.strftime("%Y%m%d"),
        "yyyymm": today.strftime("%Y%m"),
        "yy": today.strftime("%y"),
        "project": (getattr(record, "project", "") or "").strip(),
        "model": (getattr(record, "product", "") or "").strip(),
        "sn": (getattr(record, "sn", "") or "").strip(),
        "customer": (customer or "").strip(),
        "seq": str(seq),
        "seq:03d": "%03d" % seq,
        "seq:02d": "%02d" % seq,
    }
    text = rule or DEFAULT_CONFIG["report_rule"]
    # 先替换带格式的 seq，再替换普通占位符
    for key in ("seq:03d", "seq:02d"):
        text = text.replace("{" + key + "}", values[key])
    def _rep(m):
        key = m.group(1)
        return values.get(key, m.group(0))
    text = re.sub(r"\{([A-Za-z0-9_:]+)\}", _rep, text)
    return text.strip()
