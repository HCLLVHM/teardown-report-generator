# -*- coding: utf-8 -*-
"""版式计算：动态网格、均分分页、页面顺序规划。"""
from __future__ import annotations

import math
from dataclasses import dataclass, field
from typing import List, Sequence, Tuple

# 候选网格 (列, 行)：列多用于竖图，行多用于横图
GRID_CANDIDATES = [
    (1, 1), (2, 1), (1, 2), (2, 2), (3, 1), (3, 2), (2, 3),
    (4, 2), (3, 3), (5, 2), (4, 3), (6, 2), (5, 3), (6, 3),
    (4, 4), (5, 4), (6, 4), (7, 3), (8, 2),
]


@dataclass
class PagePlan:
    kind: str                     # cover / summary / info / bom / photos
    record: object = None
    photos: Tuple = ()
    part: int = 1
    parts: int = 1
    cols: int = 1
    rows: int = 1
    items: Tuple = ()


def split_counts(total: int, per_page: int) -> List[int]:
    """把 total 张照片尽量均分到若干页，每页不超过 per_page。"""
    if total <= 0:
        return []
    per_page = max(1, int(per_page or 12))
    parts = int(math.ceil(total / float(per_page)))
    base, extra = divmod(total, parts)
    return [base + (1 if i < extra else 0) for i in range(parts)]


def median_aspect(photos: Sequence) -> float:
    if not photos:
        return 0.75
    vals = sorted(p.aspect for p in photos)
    return vals[len(vals) // 2]


def choose_grid(count: int, area_w: float, area_h: float, gap: float,
                caption_h: float = 0.0, aspect: float = 0.75,
                per_page: int = 12) -> Tuple[int, int]:
    """按实际张数选格子：在能放下 count 张的前提下，让照片画得最大。"""
    if count <= 0:
        return 1, 1
    aspect = max(0.2, min(5.0, aspect or 0.75))
    best = None
    best_score = -1.0
    for cols, rows in GRID_CANDIDATES:
        cap = cols * rows
        if cap < count:
            continue
        if cap > max(24, per_page * 2):
            continue
        cell_w = (area_w - gap * (cols - 1)) / cols
        cell_h = (area_h - gap * (rows - 1)) / rows - caption_h
        if cell_w <= 0.2 or cell_h <= 0.2:
            continue
        scale = min(cell_w / aspect, cell_h / 1.0)
        empty = cap - count
        # 画得越大越好；同样大小时少留空位
        score = scale - 0.01 * empty
        if score > best_score:
            best_score = score
            best = (cols, rows)
    return best or (1, 1)


def _chunks(items: Sequence, size: int) -> List[list]:
    size = max(1, int(size))
    return [list(items[i:i + size]) for i in range(0, len(items), size)]


def plan_pages(records: Sequence, cfg) -> List[PagePlan]:
    plans: List[PagePlan] = []
    included = [r for r in records if r.photos or r.meta]
    records = included or list(records)
    total_photos = sum(len(r.photos) for r in records)

    if cfg.get("include_cover", True):
        plans.append(PagePlan("cover"))

    if (cfg.get("include_summary", True) and cfg.get("mode", "single") != "per_sn"
            and (len(records) > 1 or total_photos > 0)):
        for chunk in _chunks(records, int(cfg.get("summary_rows", 12) or 12)):
            plans.append(PagePlan("summary", items=tuple(chunk)))

    per_page = int(cfg.get("photos_per_page", 12) or 12)
    fixed = str(cfg.get("layout_mode", "auto")).lower() == "fixed"
    fixed_cols = max(1, min(10, int(cfg.get("grid_cols", 4) or 4)))
    fixed_rows = max(1, min(8, int(cfg.get("grid_rows", 3) or 3)))
    if fixed:
        per_page = fixed_cols * fixed_rows
    area_w = cfg.get("_area_w", 12.69)
    area_h = cfg.get("_area_h", 5.97)
    gap = float(cfg.get("gap", 0.10))
    cap_h = float(cfg.get("caption_height", 0.20)) if cfg.get("show_caption", True) else 0.0

    for rec in records:
        photos = list(rec.photos)
        if cfg.get("include_info", True) and (photos or rec.meta):
            plans.append(PagePlan("info", record=rec))
        if rec.notes and cfg.get("include_notes", True):
            chunks = _chunks(rec.notes, int(cfg.get("notes_rows", 14) or 14))
            for i, chunk in enumerate(chunks, 1):
                plans.append(PagePlan("notes", record=rec, items=tuple(chunk),
                                      part=i, parts=len(chunks)))
        if rec.bom and cfg.get("include_bom", True):
            chunks = _chunks(rec.bom, int(cfg.get("bom_rows", 12) or 12))
            for i, chunk in enumerate(chunks, 1):
                plans.append(PagePlan("bom", record=rec, items=tuple(chunk),
                                      part=i, parts=len(chunks)))
        counts = split_counts(len(photos), per_page)
        start = 0
        for i, n in enumerate(counts, 1):
            chunk = tuple(photos[start:start + n])
            start += n
            if fixed:
                cols, rows = fixed_cols, fixed_rows
            else:
                cols, rows = choose_grid(n, area_w, area_h, gap, cap_h,
                                         median_aspect(chunk), per_page)
            plans.append(PagePlan("photos", record=rec, photos=chunk,
                                  part=i, parts=len(counts), cols=cols, rows=rows))
    return plans
