# -*- coding: utf-8 -*-
"""PPT 渲染：封面、SN 清单、SN 明细、BOM、拆机记录、照片页。"""
from __future__ import annotations

import datetime
import os
import shutil
import tempfile
from pathlib import Path
from typing import Callable, Dict, List, Sequence

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from . import i18n
from .config import VERSION, sanitize_name
from .layout import PagePlan, plan_pages
from .photos import ImagePreparer

PASS_COLOR = (30, 158, 90)
FAIL_COLOR = (214, 69, 69)


class UserError(Exception):
    """给用户看的错误。"""


def _rgb(t):
    if isinstance(t, RGBColor):
        return t
    return RGBColor(*t)


def hex_to_rgb(text: str):
    text = (text or "").strip().lstrip("#")
    if len(text) == 6:
        try:
            return tuple(int(text[i:i + 2], 16) for i in (0, 2, 4))
        except ValueError:
            pass
    return (46, 107, 230)


def _fit(aw: float, ah: float, maxw: float, maxh: float):
    if aw <= 0 or ah <= 0:
        return maxw, maxh
    scale = min(maxw / float(aw), maxh / float(ah))
    return aw * scale, ah * scale


def _unique(items):
    seen, out = set(), []
    for x in items:
        if x and x not in seen:
            seen.add(x)
            out.append(x)
    return out


def _join(parts, sep=" "):
    return sep.join(str(p).strip() for p in parts if p and str(p).strip())


def result_label(lang: str, raw: str) -> str:
    low = (raw or "").strip().lower()
    if low in ("pass", "p", "ok", "通过", "合格", "đạt", "yes", "y"):
        return i18n.rt(lang, "res_pass")
    if low in ("fail", "f", "ng", "ngfail", "不通过", "不合格", "không đạt", "no", "n"):
        return i18n.rt(lang, "res_fail")
    return raw or ""


def result_color(raw: str):
    low = (raw or "").strip().lower()
    if low in ("pass", "p", "ok", "通过", "合格", "đạt", "yes", "y"):
        return PASS_COLOR
    if low in ("fail", "f", "ng", "不通过", "不合格", "không đạt", "no", "n"):
        return FAIL_COLOR
    return None


class ReportBuilder:
    def __init__(self, cfg: dict, template: str):
        self.cfg = cfg
        self.lang = cfg.get("report_lang", "en")
        self.ui_lang = cfg.get("ui_lang", "zh")
        self.prs = Presentation(str(template))
        self.emu_in = 914400.0
        self.W = self.prs.slide_width / self.emu_in
        self.H = self.prs.slide_height / self.emu_in
        self._tpl_slides = list(self.prs.slides)
        self.layout = self._pick_layout()
        self.tmpdir = tempfile.mkdtemp(prefix="teardown_")
        self.preparer = ImagePreparer(cfg, self.tmpdir)
        self.accent = hex_to_rgb(cfg.get("accent_color"))
        self.text_color = hex_to_rgb(cfg.get("text_color"))
        self.muted = hex_to_rgb(cfg.get("muted_color"))
        self.font_name = (cfg.get("font_name_cjk") if self.lang == "zh"
                          else cfg.get("font_name")) or "Arial"
        self.pages_added = 0
        self.total_photos = 0
        self.failures: List[Dict] = []
        self.failed_photos: List[Dict] = []
        self.header_text = str(cfg.get("header_text") or "").strip()
        self.footer_text = str(cfg.get("footer_text") or "").strip()
        self.logo_path = str(cfg.get("logo_path") or "").strip()
        self.show_page_numbers = bool(cfg.get("show_page_numbers", True))

    # -- 基础 ---------------------------------------------------------
    def _pick_layout(self):
        if self._tpl_slides:
            lay = self._tpl_slides[0].slide_layout
            if len([s for s in lay.shapes if s.is_placeholder]) == 0:
                return lay
        best, best_n = None, 999
        for master in self.prs.slide_masters:
            for lay in master.slide_layouts:
                n = len([s for s in lay.shapes if s.is_placeholder])
                if n < best_n:
                    best, best_n = lay, n
                    if n == 0:
                        return lay
        if best is None:
            raise UserError(i18n.t(self.ui_lang, "err_no_layout"))
        return best

    def new_slide(self):
        slide = self.prs.slides.add_slide(self.layout)
        self.pages_added += 1
        self._decorate(slide)
        return slide

    def _decorate(self, slide):
        """在模板母版之上叠加可配置的页眉/页脚/Logo。"""
        if self.footer_text:
            self.add_text(slide, self.footer_text, self.W * 0.18, self.H - 0.62,
                          self.W * 0.64, 0.24, size=8, color=self.muted,
                          align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        if self.logo_path:
            try:
                lp = Path(self.logo_path)
                if lp.exists():
                    slide.shapes.add_picture(str(lp), Inches(self.W - 1.72),
                                             Inches(self.H - 0.55), width=Inches(1.35))
            except Exception:
                pass

    def finish(self, out_path: str) -> str:
        for slide in self._tpl_slides:
            self._drop_slide(slide)
        Path(out_path).parent.mkdir(parents=True, exist_ok=True)
        self.prs.save(out_path)
        return out_path

    def _drop_slide(self, slide) -> None:
        r_id = None
        for rid, rel in self.prs.part.rels.items():
            if getattr(rel, "target_part", None) is slide.part and rel.reltype.endswith("/slide"):
                r_id = rid
                break
        sld_id_lst = self.prs.slides._sldIdLst
        for sld_id in list(sld_id_lst):
            if sld_id.get(qn("r:id")) == r_id:
                sld_id_lst.remove(sld_id)
                break

    def cleanup(self) -> None:
        shutil.rmtree(self.tmpdir, ignore_errors=True)

    # -- 文本 / 图形 ---------------------------------------------------
    def _style_run(self, run, size=None, bold=None, color=None, italic=None):
        f = run.font
        if size:
            f.size = Pt(size)
        if bold is not None:
            f.bold = bold
        if italic is not None:
            f.italic = italic
        if color:
            f.color.rgb = _rgb(color)
        if self.font_name:
            f.name = self.font_name
            rPr = run._r.get_or_add_rPr()
            if rPr.find(qn("a:ea")) is None:
                ea = rPr.makeelement(qn("a:ea"), {})
                ea.set("typeface", self.font_name)
                latin = rPr.find(qn("a:latin"))
                if latin is not None:
                    latin.addnext(ea)
                else:
                    rPr.append(ea)

    def add_text(self, slide, text, x, y, w, h, size=12, bold=False, color=None,
                 align=None, anchor=None, italic=None):
        box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = box.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.02)
        tf.margin_right = Inches(0.02)
        tf.margin_top = 0
        tf.margin_bottom = 0
        if anchor is not None:
            tf.vertical_anchor = anchor
        p = tf.paragraphs[0]
        p.alignment = align if align is not None else PP_ALIGN.LEFT
        run = p.add_run()
        run.text = str(text)
        self._style_run(run, size=size, bold=bold, color=color or self.text_color,
                        italic=italic)
        return box

    def add_rule(self, slide, x, y, w, thickness=0.03, color=None):
        from pptx.enum.shapes import MSO_SHAPE

        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y),
                                       Inches(w), Inches(thickness))
        shape.fill.solid()
        shape.fill.fore_color.rgb = _rgb(color or self.accent)
        shape.line.fill.background()
        try:
            shape.shadow.inherit = False
        except Exception:
            pass
        return shape

    def _title_block(self, slide, text, extra="", page_no=0, total=0):
        ml = self.cfg["margin_left"]
        self.add_text(slide, text, ml, 0.26, self.W - 2 * ml - 3.2, 0.46,
                      size=self.cfg.get("title_font", 18), bold=True,
                      anchor=MSO_ANCHOR.MIDDLE)
        self.add_rule(slide, ml, 0.80, self.W - 2 * ml, 0.025)
        right = extra
        if self.show_page_numbers and page_no:
            right = (extra + "  ·  " if extra else "") + i18n.rt(
                self.lang, "page_of", i=page_no, n=total)
        if self.header_text:
            right = (self.header_text + ("  ·  " + right if right else ""))
        if right:
            self.add_text(slide, right, self.W - ml - 3.2, 0.30, 3.2, 0.36,
                          size=9, color=self.muted, align=PP_ALIGN.RIGHT,
                          anchor=MSO_ANCHOR.MIDDLE)

    def _fill_cell(self, cell, color):
        cell.fill.solid()
        cell.fill.fore_color.rgb = _rgb(color)

    def _format_cell(self, cell, size=9, bold=False, color=None, align=None):
        cell.margin_left = Inches(0.06)
        cell.margin_right = Inches(0.06)
        cell.margin_top = Inches(0.02)
        cell.margin_bottom = Inches(0.02)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        for p in cell.text_frame.paragraphs:
            p.alignment = align if align is not None else PP_ALIGN.LEFT
            for run in p.runs:
                self._style_run(run, size=size, bold=bold,
                                color=color or self.text_color)

    def _frame_picture(self, pic):
        try:
            pic.line.color.rgb = _rgb((214, 219, 226))
            pic.line.width = Pt(0.75)
        except Exception:
            pass

    def _table(self, slide, top, cols, widths, rows, header_size=10, body_size=9.5,
               row_h=None):
        row_h = row_h or min(0.40, (self.H - top - 0.65) / max(len(rows) + 1, 1))
        avail = self.W - self.cfg["margin_left"] - self.cfg["margin_right"]
        total_w = sum(widths) or 1.0
        if total_w > avail:
            widths = [w * avail / total_w for w in widths]
        shape = slide.shapes.add_table(len(rows) + 1, len(cols),
                                       Inches(self.cfg["margin_left"]), Inches(top),
                                       Inches(sum(widths)), Inches(row_h * (len(rows) + 1)))
        table = shape.table
        for i, w in enumerate(widths):
            table.columns[i].width = Inches(w)
        for r in range(len(rows) + 1):
            table.rows[r].height = Inches(row_h)
        for c, name in enumerate(cols):
            cell = table.cell(0, c)
            cell.text = str(name)
            self._fill_cell(cell, self.accent)
            self._format_cell(cell, size=header_size, bold=True,
                              color=(255, 255, 255), align=PP_ALIGN.CENTER)
        for i, values in enumerate(rows, 1):
            for c, val in enumerate(values):
                cell = table.cell(i, c)
                cell.text = "" if val is None else str(val)
                self._fill_cell(cell, (255, 255, 255) if i % 2 else (247, 249, 252))
                self._format_cell(cell, size=body_size,
                                  align=PP_ALIGN.LEFT if c == len(values) - 1
                                  else PP_ALIGN.CENTER)
        return table

    # -- 封面 ---------------------------------------------------------
    def render_cover(self, slide, records: Sequence, total_photos: int):
        rec0 = records[0] if records else None
        products = _unique([r.product for r in records])
        projects = _unique([r.project for r in records])
        cfg = self.cfg
        title = cfg.get("cover_title") or i18n.rt(self.lang, "cover_title")
        subtitle = cfg.get("cover_subtitle") or i18n.rt(self.lang, "cover_subtitle")

        self.add_text(slide, title, 0, 1.30, self.W, 0.95, size=42, bold=True,
                      align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        self.add_text(slide, _join([subtitle, " / ".join(products),
                                    " / ".join(projects)]), 0, 2.26, self.W, 0.42,
                      size=15, color=self.muted, align=PP_ALIGN.CENTER,
                      anchor=MSO_ANCHOR.MIDDLE, italic=True)
        self.add_rule(slide, self.W / 2 - 1.2, 2.82, 2.4, 0.035)

        meta0 = rec0.meta if rec0 else {}
        report_nos = _unique([r.get("report_no") for r in records])
        lines = []
        if products:
            lines.append((i18n.rt(self.lang, "lbl_model"), " / ".join(products)))
        if projects:
            lines.append((i18n.rt(self.lang, "lbl_project"), " / ".join(projects)))
        if _unique([r.get("project_no") for r in records]):
            lines.append((i18n.rt(self.lang, "lbl_project_no"),
                          " / ".join(_unique([r.get("project_no") for r in records]))))
        if report_nos:
            lines.append((i18n.rt(self.lang, "lbl_report_no"), " / ".join(report_nos)))
        customers = _unique([r.get("customer") for r in records])
        if customers:
            lines.append((i18n.rt(self.lang, "lbl_customer"), " / ".join(customers)))
        testers = _unique([r.get("tester") for r in records])
        if testers:
            lines.append((i18n.rt(self.lang, "lbl_tester"), " / ".join(testers)))
        dates = _unique([r.get("test_date") for r in records])
        lines.append((i18n.rt(self.lang, "lbl_date"),
                      dates[0] if dates else datetime.date.today().strftime("%Y-%m-%d")))
        lines.append((i18n.rt(self.lang, "lbl_sn_count"),
                      "%d %s" % (len(records), i18n.rt(self.lang, "unit_sn"))))
        lines.append((i18n.rt(self.lang, "lbl_photo_count"),
                      "%d %s" % (total_photos, i18n.rt(self.lang, "unit_photo"))))

        avail_h = (self.H - 1.02) - 3.24
        step = min(0.48, avail_h / max(len(lines), 1))
        line_h = max(0.26, step - 0.05)
        label_size = 11 if step >= 0.36 else 10.5
        value_size = 12 if step >= 0.36 else 11
        y = max(3.20, 3.20 + (avail_h - step * len(lines)) / 2)
        for label, value in lines:
            self.add_text(slide, label, self.W / 2 - 2.55, y, 1.75, line_h,
                          size=label_size, color=self.muted, align=PP_ALIGN.RIGHT,
                          anchor=MSO_ANCHOR.MIDDLE)
            self.add_text(slide, value, self.W / 2 - 0.62, y, 3.6, line_h,
                          size=value_size, bold=True, align=PP_ALIGN.LEFT,
                          anchor=MSO_ANCHOR.MIDDLE)
            y += step
        self.add_text(slide, i18n.rt(self.lang, "lbl_generated_by", v=cfg.get("_version", VERSION)),
                      self.W / 2 - 2.8, self.H - 0.72, 5.6, 0.3, size=9,
                      color=self.muted, align=PP_ALIGN.CENTER)

    # -- SN 清单 -------------------------------------------------------
    def _summary_columns(self, records):
        has_model = any(r.product for r in records)
        has_proj = any(r.project for r in records)
        has_result = any(r.get("result") for r in records)
        cols, keys = [i18n.rt(self.lang, "th_index")], ["idx"]
        if has_model:
            cols.append(i18n.rt(self.lang, "th_model"))
            keys.append("model")
        if has_proj:
            cols.append(i18n.rt(self.lang, "th_project"))
            keys.append("project")
        cols.append(i18n.rt(self.lang, "th_sn"))
        keys.append("sn")
        if has_result:
            cols.append(i18n.rt(self.lang, "th_result"))
            keys.append("result")
        cols.append(i18n.rt(self.lang, "th_photos"))
        keys.append("photos")
        return cols, keys

    def render_summary(self, slide, records: Sequence, start_index=1,
                       page_no=0, total=0):
        self._title_block(slide, i18n.rt(self.lang, "t_sn_list"), "", page_no, total)
        area_w = self.W - self.cfg["margin_left"] - self.cfg["margin_right"]
        cols, keys = self._summary_columns(records)
        fixed = {"idx": 0.75, "result": 1.15, "photos": 1.05}
        flex = [k for k in keys if k not in fixed]
        remaining = area_w - sum(fixed.get(k, 0) for k in keys if k in fixed)
        weights = {"model": 1.4, "project": 1.3, "sn": 3.2}
        total_w = sum(weights.get(k, 1.0) for k in flex) or 1.0
        widths = dict(fixed)
        for k in flex:
            widths[k] = remaining * weights.get(k, 1.0) / total_w
        rows = []
        for i, rec in enumerate(records, start_index):
            row = {"idx": i, "model": rec.product or "-", "project": rec.project or "-",
                   "sn": rec.sn, "photos": len(rec.photos),
                   "result": result_label(self.lang, rec.get("result")) or "-"}
            rows.append([row[k] for k in keys])
        self._table(slide, 1.12, cols, [widths[k] for k in keys], rows)
        return len(rows)

    # -- SN 明细 -------------------------------------------------------
    def render_info(self, slide, rec, index=1, sn_total=1, page_no=0, total=0):
        ml = self.cfg["margin_left"]
        title = i18n.rt(self.lang, "t_sn_info")
        if sn_total > 1:
            title = "%s  %d / %d" % (title, index, sn_total)
        self._title_block(slide, title, "", page_no, total)

        # 大 SN
        self.add_text(slide, rec.sn, ml, 1.16, 7.2, 0.62, size=26, bold=True)
        self.add_rule(slide, ml, 1.90, 1.05, 0.05)

        fields = [
            ("lbl_pn", rec.get("pn")),
            ("lbl_batch", rec.get("batch")),
            ("lbl_stage", rec.get("stage")),
            ("lbl_test_date", rec.get("test_date")),
            ("lbl_tester", rec.get("tester")),
            ("lbl_customer", rec.get("customer")),
            ("lbl_report_no", rec.get("report_no")),
            ("lbl_result", result_label(self.lang, rec.get("result"))),
            ("lbl_issue", rec.get("issue")),
        ]
        rows = [(i18n.rt(self.lang, k), v) for k, v in fields if v]
        n_portrait = sum(1 for p in rec.photos if p.height >= p.width)
        n_land = len(rec.photos) - n_portrait
        if rec.photos:
            if n_portrait and n_land:
                count_txt = i18n.rt(self.lang, "count_photos",
                                    n=len(rec.photos), p=n_portrait, l=n_land)
            else:
                count_txt = "%d %s" % (len(rec.photos),
                                       i18n.rt(self.lang, "unit_photo"))
            rows.append((i18n.rt(self.lang, "lbl_photos"), count_txt))
        if rec.project:
            rows.insert(0, (i18n.rt(self.lang, "lbl_project"), rec.project))
        if rec.product:
            rows.insert(0, (i18n.rt(self.lang, "lbl_model"), rec.product))
        if rec.photos:
            stems = _unique([p.stem for p in rec.photos])
            rows.append((i18n.rt(self.lang, "lbl_photo_range"),
                         "%s ~ %s" % (stems[0], stems[-1]) if len(stems) > 1 else stems[0]))
        rows.append((i18n.rt(self.lang, "lbl_folder"), rec.sn))

        max_rows = 11
        rows = rows[:max_rows]
        line_h = 0.42 if len(rows) <= 7 else max(0.30, 3.55 / max(len(rows), 1))
        y = 2.16
        for label, value in rows:
            color = None
            if label == i18n.rt(self.lang, "lbl_result"):
                color = result_color(rec.get("result"))
            self.add_text(slide, label, ml, y, 1.55, line_h, size=10,
                          color=self.muted, anchor=MSO_ANCHOR.MIDDLE)
            box_h = line_h
            size = 11
            if len(str(value)) > 60:
                size = 9
            self.add_text(slide, value, ml + 1.60, y, 5.35, box_h, size=size,
                          bold=label in (i18n.rt(self.lang, "lbl_model"),
                                         i18n.rt(self.lang, "lbl_result")),
                          color=color, anchor=MSO_ANCHOR.MIDDLE)
            y += line_h

        # 右侧首图预览
        if rec.photos:
            photo = rec.photos[0]
            px = self.W * 0.585
            pw = self.W - px - self.cfg["margin_right"]
            ph = self.H - 2.35
            w, h = _fit(photo.width, photo.height, pw, ph - 0.3)
            try:
                src = self.preparer.prepare(photo)
                pic = slide.shapes.add_picture(src, Inches(px + (pw - w) / 2),
                                               Inches(1.95), width=Inches(w), height=Inches(h))
                self._frame_picture(pic)
                self.add_text(slide, i18n.rt(self.lang, "preview", name=photo.name),
                              px, 1.95 + h + 0.06, pw, 0.28, size=8,
                              color=self.muted, align=PP_ALIGN.CENTER)
            except Exception as exc:
                msg = i18n.rt(self.lang, "img_preview_failed", name=photo.name)
                self.failures.append({"path": str(photo.path), "sn": rec.sn, "error": msg})
                self.failed_photos.append({"path": str(photo.path), "sn": rec.sn,
                                           "error": str(exc)})

    # -- BOM -----------------------------------------------------------
    def render_bom(self, slide, rec, rows: Sequence, part=1, parts=1, page_no=0, total=0):
        title = "%s · %s" % (i18n.rt(self.lang, "t_bom"), rec.sn)
        if parts > 1:
            title = "%s  (%d/%d)" % (title, part, parts)
        self._title_block(slide, title, "", page_no, total)
        cols = [i18n.rt(self.lang, "th_index"), "RefDes", "Description",
                "P/N", "Manufacturer", "Qty", "Remark"]
        widths = [0.65, 1.2, 3.7, 1.9, 2.2, 0.7, 2.35]
        body = []
        for i, b in enumerate(rows, 1):
            body.append([i, b.refdes, b.description, b.part_number,
                         b.manufacturer, b.qty, b.remark])
        self._table(slide, 1.12, cols, widths, body, body_size=9)

    # -- 拆机记录 -------------------------------------------------------
    def render_notes(self, slide, rec, rows: Sequence, page_no=0, total=0):
        title = "%s · %s" % (i18n.rt(self.lang, "t_notes"), rec.sn)
        self._title_block(slide, title, "", page_no, total)
        cols = [i18n.rt(self.lang, "th_index"), "Item", "Detail", "Remark"]
        widths = [0.65, 2.9, 6.2, 2.95]
        body = [[i, r.get("item", ""), r.get("detail", ""), r.get("remark", "")]
                for i, r in enumerate(rows, 1)]
        self._table(slide, 1.12, cols, widths, body, body_size=9)

    # -- 照片页 ---------------------------------------------------------
    def render_photos(self, slide, plan: PagePlan, total_pages: int, page_no: int):
        cfg = self.cfg
        rec = plan.record
        title = i18n.rt(self.lang, "photo_title", model=rec.product,
                        project=rec.project, sn=rec.sn)
        title = " ".join(title.split())
        sub = i18n.rt(self.lang, "photos_part", i=plan.part, n=plan.parts) \
            if plan.parts > 1 else ""
        self._title_block(slide, title.strip(), sub, page_no, total_pages)

        area_x = cfg["margin_left"]
        area_y = cfg["margin_top"]
        area_w = self.W - cfg["margin_left"] - cfg["margin_right"]
        area_h = self.H - cfg["margin_top"] - cfg["margin_bottom"]
        cols, rows = plan.cols, plan.rows
        gap = cfg["gap"]
        cell_w = (area_w - gap * (cols - 1)) / cols
        cell_h = (area_h - gap * (rows - 1)) / rows
        used_rows = max(1, (len(plan.photos) + cols - 1) // cols)
        start_y = area_y + (area_h - (used_rows * cell_h + gap * (used_rows - 1))) / 2.0
        cap_h = cfg["caption_height"] if cfg.get("show_caption", True) else 0.0

        for i, photo in enumerate(plan.photos):
            r, c = divmod(i, cols)
            cx = area_x + c * (cell_w + gap)
            cy = start_y + r * (cell_h + gap)
            photo_w = cell_w
            photo_h = cell_h - cap_h - (0.03 if cap_h else 0)
            w, h = _fit(photo.width, photo.height, photo_w, photo_h)
            px = cx + (photo_w - w) / 2
            try:
                src = self.preparer.prepare(photo)
                pic = slide.shapes.add_picture(src, Inches(px), Inches(cy),
                                               width=Inches(w), height=Inches(h))
                self._frame_picture(pic)
                self.total_photos += 1
            except Exception as exc:
                msg = i18n.rt(self.lang, "img_add_failed", name=photo.name)
                self.failures.append({"path": str(photo.path), "sn": rec.sn, "error": msg})
                self.failed_photos.append({"path": str(photo.path), "sn": rec.sn,
                                           "error": str(exc)})
                self.add_text(slide, i18n.rt(self.lang, "img_placeholder") + "\n" + photo.name, cx, cy, photo_w,
                              photo_h, size=9, color=(200, 60, 60),
                              align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
            if cap_h:
                self.add_text(slide, photo.stem, cx, cy + photo_h + 0.03, photo_w,
                              cap_h, size=cfg.get("caption_font", 8), color=self.muted,
                              align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # -- 数据体检页 -----------------------------------------------------
    def render_issues(self, slide, issues, page_no, total):
        self._title_block(slide, i18n.rt(self.lang, "t_issues"), "", page_no, total)
        from . import health
        cols = ["#", "Level", "Code", "Message"]
        widths = [0.55, 0.9, 2.2, 9.0]
        body = []
        for i, issue in enumerate(issues, 1):
            body.append([i, str(issue.get("severity", "")).upper(),
                         str(issue.get("code", "")),
                         health.issue_text(self.lang, issue)])
        self._table(slide, 1.12, cols, widths, body, body_size=8.5)

    # -- 主流程 ---------------------------------------------------------
    def build(self, records: Sequence, out_path: str,
              progress: Callable[[str, int], None] = None,
              issues: Sequence = None) -> Dict:
        progress = progress or (lambda m, p: None)
        cfg = dict(self.cfg)
        cfg["_area_w"] = self.W - cfg["margin_left"] - cfg["margin_right"]
        cfg["_area_h"] = self.H - cfg["margin_top"] - cfg["margin_bottom"]
        cfg["_version"] = cfg.get("_version", VERSION)
        pages = plan_pages(records, cfg)
        issue_list = list(issues or [])
        include_issue_page = bool(cfg.get("include_issues", False)) and bool(issue_list)
        total = len(pages) + (1 if include_issue_page else 0)
        total_photos = sum(len(r.photos) for r in records)
        info_i = 0
        summary_start = 1
        for i, plan in enumerate(pages, 1):
            slide = self.new_slide()
            if plan.kind == "cover":
                progress(i18n.t(self.ui_lang, "log_cover"), i)
                self.render_cover(slide, records, total_photos)
            elif plan.kind == "summary":
                progress(i18n.t(self.ui_lang, "log_summary"), i)
                self.render_summary(slide, plan.items, summary_start, i, total)
                summary_start += len(plan.items)
            elif plan.kind == "info":
                info_i += 1
                progress(i18n.t(self.ui_lang, "log_detail", sn=plan.record.sn), i)
                self.render_info(slide, plan.record, info_i, len(records), i, total)
            elif plan.kind == "bom":
                progress(i18n.t(self.ui_lang, "log_bom", sn=plan.record.sn), i)
                self.render_bom(slide, plan.record, plan.items, plan.part, plan.parts, i, total)
            elif plan.kind == "notes":
                progress(i18n.t(self.ui_lang, "log_notes", sn=plan.record.sn), i)
                self.render_notes(slide, plan.record, plan.items, i, total)
            elif plan.kind == "photos":
                progress(i18n.t(self.ui_lang, "log_photos", sn=plan.record.sn), i)
                self.render_photos(slide, plan, total, i)
        if include_issue_page:
            slide = self.new_slide()
            self.render_issues(slide, issue_list, total, total)
        self.finish(out_path)
        progress(i18n.t(self.ui_lang, "log_save"), total)
        return {"pages": total, "photos": self.total_photos,
                "sns": len(records), "failures": list(self.failures),
                "failed_photos": list(self.failed_photos),
                "saved_bytes": self.preparer.saved_bytes}
