# -*- coding: utf-8 -*-
"""PPT 模板校验与报告样式占位符检查（V1.4）。

模板约定：导入的 .pptx 作为 PowerPoint 主题/母版与版式来源，渲染时复用其
母版页眉页脚/logo/背景；封面标题、副标题、页眉文字、页脚文字、logo、字体、
配色与每页网格由模板配置页设置（保存在 config.user.json）。
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import Dict, List

HEX_RE = re.compile(r"^#?[0-9a-fA-F]{6}$")
IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp")

STYLE_FIELDS = [
    ("cover_title", "封面标题"),
    ("cover_subtitle", "封面副标题"),
    ("header_text", "页眉文字"),
    ("footer_text", "页脚文字"),
    ("logo_path", "Logo"),
    ("font_name", "西文字体"),
    ("font_name_cjk", "中文字体"),
    ("title_font", "标题字号"),
    ("caption_font", "照片说明字号"),
    ("accent_color", "主色"),
    ("text_color", "正文颜色"),
    ("muted_color", "次要文字颜色"),
    ("photos_per_page", "每页照片数"),
]


def validate_template(path) -> Dict:
    """打开 PPT 模板，检查文件可用性与母版/版式。"""
    p = Path(str(path or ""))
    out = {"ok": False, "path": str(p), "errors": [], "warnings": [],
           "slides": 0, "layouts": [], "width": 0.0, "height": 0.0,
           "ratio_ok": False}
    if not p.exists():
        out["errors"].append("PPT 模板不存在：%s" % p)
        return out
    if p.suffix.lower() != ".pptx":
        out["errors"].append("PPT 模板必须是 .pptx 文件：%s" % p.name)
        return out
    try:
        from pptx import Presentation
        prs = Presentation(str(p))
    except Exception as exc:
        out["errors"].append("PPT 模板无法打开：%s" % exc)
        return out
    out["slides"] = len(prs.slides)
    out["width"] = round(prs.slide_width / 914400.0, 3)
    out["height"] = round(prs.slide_height / 914400.0, 3)
    ratio = (out["width"] / out["height"]) if out["height"] else 0
    out["ratio_ok"] = abs(ratio - 16.0 / 9.0) <= 0.08
    if not out["ratio_ok"]:
        out["warnings"].append(
            "模板页面比例 %.2f 不是 16:9（%.2f × %.2f 英寸），生成页可能留白或变形"
            % (ratio, out["width"], out["height"]))
    try:
        for master in prs.slide_masters:
            for lay in master.slide_layouts:
                if lay.name not in out["layouts"]:
                    out["layouts"].append(lay.name)
    except Exception:
        pass
    if not out["layouts"]:
        out["errors"].append("PPT 模板里没有任何可用版式（slide layout）")
    if out["slides"] == 0:
        out["warnings"].append("PPT 模板里没有示例幻灯片，将只使用母版背景")
    out["ok"] = not out["errors"]
    return out


def style_checks(cfg: Dict) -> List[Dict]:
    """检查模板配置页的各项占位符（返回逐项状态，供界面/清单显示）。"""
    checks: List[Dict] = []
    labels = dict(STYLE_FIELDS)
    for key, label in STYLE_FIELDS:
        val = cfg.get(key, "")
        status, detail = "ok", ""
        if key in ("cover_title", "cover_subtitle"):
            detail = str(val) if str(val or "").strip() else "使用默认文案"
        elif key in ("header_text", "footer_text"):
            if str(val or "").strip():
                detail = str(val)
            else:
                detail = ("使用模板母版默认页脚" if key == "footer_text"
                          else "未设置（不显示页眉）")
                status = "info"
        elif key == "logo_path":
            if str(val or "").strip():
                lp = Path(str(val))
                if not lp.exists():
                    status, detail = "error", "Logo 文件不存在：%s" % lp
                elif lp.suffix.lower() not in IMAGE_EXTS:
                    status, detail = "error", "Logo 必须是 PNG/JPG/BMP 等图片"
                else:
                    detail = lp.name
            else:
                detail, status = "使用模板母版默认 logo", "info"
        elif key in ("font_name", "font_name_cjk"):
            if str(val or "").strip():
                detail = str(val)
            else:
                status, detail = "error", "字体不能为空"
        elif key in ("title_font", "caption_font", "photos_per_page"):
            try:
                num = int(val)
                if key == "photos_per_page":
                    if not (1 <= num <= 40):
                        raise ValueError
                elif not (5 <= num <= 60):
                    raise ValueError
                detail = str(num)
            except Exception:
                status, detail = "error", "必须是范围内的整数"
        else:  # 颜色
            if HEX_RE.match(str(val or "")):
                detail = str(val)
            else:
                status, detail = "error", "需为 #RRGGBB 颜色值"
        checks.append({"key": key, "label": label, "status": status,
                       "detail": detail})
    return checks


def validate_all(cfg: Dict, template_path) -> Dict:
    res = validate_template(template_path)
    checks = style_checks(cfg)
    res["style_checks"] = checks
    res["style_errors"] = [c for c in checks if c["status"] == "error"]
    res["ok"] = bool(res.get("ok")) and not res["style_errors"]
    return res
