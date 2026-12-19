# -*- coding: utf-8 -*-
"""数据模型：照片、SN 记录、报告元数据。"""
from __future__ import annotations

import os
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List


@dataclass
class Photo:
    path: Path
    width: int
    height: int
    fmt: str = "JPEG"
    taken: str = ""

    @property
    def name(self) -> str:
        return self.path.name

    @property
    def stem(self) -> str:
        return self.path.stem

    @property
    def size_bytes(self) -> int:
        try:
            return self.path.stat().st_size
        except OSError:
            return 0

    @property
    def aspect(self) -> float:
        if self.height <= 0:
            return 1.0
        return self.width / float(self.height)


# 元数据字段（键名固定，界面/Excel 用别名映射到这些键）
META_KEYS = (
    "report_no", "customer", "tester", "test_date",
    "pn", "batch", "stage", "result", "issue", "project_no",
)


@dataclass
class BomRow:
    refdes: str = ""
    description: str = ""
    part_number: str = ""
    manufacturer: str = ""
    qty: str = ""
    remark: str = ""


@dataclass
class Record:
    sn: str
    product: str = ""
    project: str = ""
    folder: str = ""
    photos: List[Photo] = field(default_factory=list)
    meta: Dict[str, str] = field(default_factory=dict)
    bom: List[BomRow] = field(default_factory=list)
    notes: List[Dict[str, str]] = field(default_factory=list)
    sources: List[str] = field(default_factory=list)

    def get(self, key: str, default: str = "") -> str:
        value = (self.meta or {}).get(key, "")
        return value if value not in (None, "") else default

    def has_meta(self) -> bool:
        return any((self.meta or {}).get(k) for k in META_KEYS)
