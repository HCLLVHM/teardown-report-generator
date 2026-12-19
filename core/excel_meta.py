# -*- coding: utf-8 -*-
"""读取记录表（xlsx / xlsm / csv）：SN 清单、BOM、拆机记录。
表头支持中 / 英 / 越 多种写法，自动识别前 10 行里的表头；优先按 sheet 名分类。"""
from __future__ import annotations

import csv
import datetime
import re
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from . import i18n
from .model import BomRow, Record

_SN_NAMES = ["sn", "s/n", "serialnumber", "serialno", "sn码", "序列号", "序列號",
             "机身号", "机身码", "soserial", "sosn", "mãsn", "sn number", "no"]


def norm_header(text) -> str:
    text = str(text or "").strip().lower()
    return re.sub(r"[^0-9a-z\u00c0-\u1ef9\u4e00-\u9fff]+", "", text)


def norm_sn(text) -> str:
    return re.sub(r"[^0-9A-Za-z]+", "", str(text or "")).upper()


ALIASES = {
    "sn": _SN_NAMES,
    "model": ["model", "modelno", "modelnumber", "型号", "产品型号", "机型",
              "mẫu", "mẫumáy", "model name"],
    "project": ["project", "projectname", "项目", "测试项目", "项目名称",
                "dựán", "tên dựán"],
    "project_no": ["projectno", "projectnumber", "项目号", "项目编号", "专案号",
                   "sốdựán"],
    "pn": ["pn", "p/n", "partnumber", "partno", "料号", "部件号", "物料编码",
           "mãlinhkiện", "mãvậtliệu", "part no"],
    "batch": ["batch", "lot", "batchno", "lotno", "批次", "批号", "lô", "sốlô",
              "batch/lot", "batch lot"],
    "stage": ["stage", "phase", "阶段", "试产阶段", "giaiđoạn", "giai đoạn"],
    "test_date": ["testdate", "date", "测试日期", "日期", "ngày", "ngàytest"],
    "tester": ["tester", "testedby", "testerin", "testerinitial", "测试人",
               "测试员", "测试人员", "ngườikiểm tra", "ngườitest", "người test"],
    "result": ["result", "conclusion", "verdict", "结论", "结果", "判定",
               "kếtquả"],
    "customer": ["customer", "client", "客户", "客户名称", "kháchhàng"],
    "report_no": ["reportno", "reportnumber", "报告编号", "报告号",
                  "sốbáo cáo"],
    "issue": ["issue", "issuesummary", "问题摘要", "问题描述", "不良描述",
              "vấnđề", "môtảvấnđề"],
}

BOM_ALIASES = {
    "sn": _SN_NAMES,
    "refdes": ["refdes", "ref", "designator", "reference", "位号", "标号",
               "vịtrí", "vị trí"],
    "description": ["description", "desc", "item", "name", "描述", "名称",
                    "物料名称", "môtả", "tên"],
    "part_number": ["partnumber", "partno", "pn", "p/n", "料号", "物料编码",
                    "mãlinhkiện", "part number"],
    "manufacturer": ["manufacturer", "mfr", "vendor", "厂商", "制造商", "品牌",
                     "nhàsảnxuất", "hãng"],
    "qty": ["qty", "quantity", "数量", "sốlượng"],
    "remark": ["remark", "remarks", "note", "备注", "ghichú"],
}

NOTE_ALIASES = {
    "sn": _SN_NAMES,
    "item": ["item", "step", "项目", "步骤", "检查项", "hạngmục", "bước"],
    "detail": ["detail", "description", "result", "详情", "内容", "描述",
               "kếtquả", "chitiết"],
    "remark": ["remark", "note", "备注", "ghichú"],
}


def _alias_index(aliases: Dict[str, List[str]]) -> Dict[str, str]:
    idx: Dict[str, str] = {}
    for key, names in aliases.items():
        for name in names:
            idx[norm_header(name)] = key
    return idx


_SN_IDX = _alias_index(ALIASES)
_BOM_IDX = _alias_index(BOM_ALIASES)
_NOTE_IDX = _alias_index(NOTE_ALIASES)


def _match_header(row, idx: Dict[str, str]) -> Dict[int, str]:
    found: Dict[int, str] = {}
    for i, val in enumerate(row):
        key = idx.get(norm_header(val))
        if key and key not in found.values():
            found[i] = key
    return found


def _best_header(rows: List[list], idx: Dict[str, str]) -> Tuple[int, Dict[int, str]]:
    best_i, best_map = -1, {}
    for i, row in enumerate(rows[:10]):
        m = _match_header(row, idx)
        if len(m) > len(best_map):
            best_i, best_map = i, m
    return best_i, best_map


def _cell(row, i) -> str:
    if i >= len(row):
        return ""
    v = row[i]
    if v is None:
        return ""
    if isinstance(v, datetime.datetime):
        if (v.hour, v.minute, v.second) == (0, 0, 0):
            return v.date().isoformat()
        return v.strftime("%Y-%m-%d %H:%M")
    if isinstance(v, datetime.date):
        return v.isoformat()
    if isinstance(v, float) and v == int(v):
        v = int(v)
    return str(v).strip()


def _read_csv(path: Path) -> List[Tuple[str, List[list]]]:
    for enc in ("utf-8-sig", "utf-8", "gbk", "cp1258", "latin-1"):
        try:
            with path.open("r", encoding=enc, newline="") as f:
                rows = [r for r in csv.reader(f)]
            return [(path.stem, rows)]
        except UnicodeDecodeError:
            continue
        except OSError:
            return []
    return []


def _read_xlsx(path: Path) -> List[Tuple[str, List[list]]]:
    from openpyxl import load_workbook

    wb = load_workbook(path, data_only=True, read_only=True)
    out = []
    for ws in wb.worksheets:
        rows = []
        for row in ws.iter_rows(values_only=True):
            rows.append(["" if v is None else v for v in row])
        out.append((ws.title, rows))
    try:
        wb.close()
    except Exception:
        pass
    return out


class MetaBook:
    def __init__(self):
        self.sn_rows: Dict[str, Dict[str, str]] = {}
        self.bom: Dict[str, List[BomRow]] = {}
        self.notes: Dict[str, List[Dict[str, str]]] = {}
        self.raw_count = 0
        self.sheets: List[str] = []
        self.warnings: List[str] = []
        self.duplicate_sns: List[tuple] = []
        self.empty_sn_rows: List[int] = []
        self.header_issues: List[tuple] = []

    def is_empty(self) -> bool:
        return not self.sn_rows and not self.bom and not self.notes


# --------------------------------------------------------------------------
# 各 sheet 解析
# --------------------------------------------------------------------------
def _parse_sn_sheet(book: MetaBook, rows: List[list], hi: int, hmap: Dict[int, str]):
    for off, row in enumerate(rows[hi + 1:]):
        row_no = hi + 2 + off
        data = {k: _cell(row, i) for i, k in hmap.items()}
        td = data.get("test_date", "")
        if td:
            m = re.match(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", td)
            if m:
                data["test_date"] = "%s-%02d-%02d" % (
                    m.group(1), int(m.group(2)), int(m.group(3)))
        sn = data.get("sn", "")
        if not sn:
            if any(str(c).strip() for c in row if c not in (None, "")):
                book.empty_sn_rows.append(row_no)
            continue
        key = norm_sn(sn)
        if not key:
            continue
        if key in book.sn_rows:
            book.duplicate_sns.append((row_no, sn))
        book.sn_rows.setdefault(key, {}).update({k: v for k, v in data.items() if v})
        book.raw_count += 1


def _parse_bom_sheet(book: MetaBook, rows: List[list], hi: int, hmap: Dict[int, str]):
    current_sn = ""
    for row in rows[hi + 1:]:
        data = {k: _cell(row, i) for i, k in hmap.items()}
        if data.get("sn"):
            current_sn = norm_sn(data["sn"])
        if not any(data.get(k) for k in ("refdes", "part_number", "description")):
            continue
        bom = BomRow(
            refdes=data.get("refdes", ""),
            description=data.get("description", ""),
            part_number=data.get("part_number", ""),
            manufacturer=data.get("manufacturer", ""),
            qty=data.get("qty", ""),
            remark=data.get("remark", ""),
        )
        book.bom.setdefault(current_sn or "", []).append(bom)


def _parse_note_sheet(book: MetaBook, rows: List[list], hi: int, hmap: Dict[int, str]):
    current_sn = ""
    for row in rows[hi + 1:]:
        data = {k: _cell(row, i) for i, k in hmap.items()}
        if data.get("sn"):
            current_sn = norm_sn(data["sn"])
        if not any(data.get(k) for k in ("item", "detail", "remark")):
            continue
        book.notes.setdefault(current_sn or "", []).append(data)


def _sheet_kind(title: str, rows: List[list]) -> Tuple[str, int, Dict[int, str]]:
    """返回 (kind, header_row, header_map)。kind = sn / bom / note / skip。"""
    name = norm_header(title)
    is_bom = ("bom" in name) or ("物料清单" in title)
    is_note = any(w in name for w in ("teardown", "record", "note")) or \
        any(w in title for w in ("拆机", "拆解", "记录"))
    is_sn = ("sn" in name) or ("list" in name) or ("清单" in title) or \
        ("序列号" in title)

    hi_sn, map_sn = _best_header(rows, _SN_IDX)
    hi_bom, map_bom = _best_header(rows, _BOM_IDX)
    hi_note, map_note = _best_header(rows, _NOTE_IDX)

    if is_bom:
        return "bom", hi_bom, map_bom
    if is_note:
        return "note", hi_note, map_note
    if is_sn:
        return "sn", hi_sn, map_sn

    # sheet 名没有线索时按表头判断：BOM 特征字段 > SN 清单 > 拆机记录
    bom_score = sum(1 for k in ("refdes", "part_number", "manufacturer", "qty")
                    if k in map_bom.values())
    if bom_score >= 2:
        return "bom", hi_bom, map_bom
    if "sn" in map_sn.values() and len(map_sn) >= 2:
        return "sn", hi_sn, map_sn
    if any(k in map_note.values() for k in ("item", "detail")):
        return "note", hi_note, map_note
    return "skip", -1, {}


def read_meta_file(path, lang: str = "zh") -> MetaBook:
    book = MetaBook()
    p = Path(path)
    if not p.exists():
        book.warnings.append(i18n.t(lang, "warn_meta_missing", path=p))
        return book
    suffix = p.suffix.lower()
    try:
        if suffix == ".csv":
            tables = _read_csv(p)
        elif suffix in (".xlsx", ".xlsm"):
            tables = _read_xlsx(p)
        elif suffix == ".xls":
            book.warnings.append(i18n.t(lang, "warn_meta_xls", name=p.name))
            return book
        else:
            book.warnings.append(i18n.t(lang, "warn_meta_unknown", name=p.name))
            return book
    except Exception as exc:
        book.warnings.append(i18n.t(lang, "warn_meta_read", err=exc))
        return book

    for title, rows in tables:
        if not rows:
            continue
        book.sheets.append(title)
        kind, hi, hmap = _sheet_kind(title, rows)
        if kind == "skip":
            continue
        if kind == "sn":
            have = set(hmap.values())
            missing = [label for key, label in (
                ("sn", "SN"), ("project", "Project/项目"), ("result", "Result/结论"))
                if key not in have]
            if missing:
                book.header_issues.append((title, missing))
            _parse_sn_sheet(book, rows, hi, hmap)
        elif kind == "bom":
            _parse_bom_sheet(book, rows, hi, hmap)
        elif kind == "note":
            _parse_note_sheet(book, rows, hi, hmap)
    return book


def _match_key(table, key: str):
    """安全匹配：先精确，再做长度受限的包含匹配；歧义时返回 (None, True)。"""
    if not key:
        return None, False
    if key in table:
        return key, False
    if len(key) < 8:
        return None, False
    cands = []
    for k in table:
        if not k:
            continue
        short, long_ = (k, key) if len(k) <= len(key) else (key, k)
        if len(short) >= 8 and short in long_ and len(short) / len(long_) >= 0.6:
            cands.append(k)
    if not cands:
        return None, False
    cands.sort(key=len, reverse=True)
    if len(cands) > 1 and len(cands[0]) == len(cands[1]):
        return None, True
    return cands[0], False


def apply_meta(records: List[Record], book: MetaBook, cfg: dict) -> Dict[str, int]:
    """把记录表数据合并进 Record；返回匹配统计。"""
    lang = cfg.get("ui_lang", "zh")
    stats = {"matched": 0, "missed": 0, "bom": 0, "notes": 0, "ambiguous": 0}

    def lookup(table: dict, key: str):
        match, ambiguous = _match_key(table, key)
        if ambiguous:
            stats["ambiguous"] += 1
            book.warnings.append(i18n.t(lang, "warn_meta_ambiguous", sn=key))
        return table.get(match) if match else None

    for rec in records:
        data = lookup(book.sn_rows, norm_sn(rec.sn))
        if data:
            stats["matched"] += 1
            for k, v in data.items():
                if k == "sn":
                    continue
                if v:
                    rec.meta[k] = v
        elif book.sn_rows:
            stats["missed"] += 1
        # 没有记录表日期时，用照片 EXIF 拍摄日期补上（只放真实读到的信息）
        if not rec.meta.get("test_date"):
            for ph in rec.photos:
                if getattr(ph, "taken", ""):
                    rec.meta["test_date"] = ph.taken
                    break
        # 默认值（记录表优先）
        if not rec.meta.get("customer") and cfg.get("customer"):
            rec.meta["customer"] = cfg["customer"]
        if not rec.meta.get("tester") and cfg.get("tester"):
            rec.meta["tester"] = cfg["tester"]
        if not rec.meta.get("project_no"):
            rec.meta["project_no"] = ""
        key = norm_sn(rec.sn)
        bom = lookup(book.bom, key)
        if bom:
            rec.bom = list(bom)
            stats["bom"] += 1
        notes = lookup(book.notes, key)
        if notes:
            rec.notes = list(notes)
            stats["notes"] += 1
    return stats
