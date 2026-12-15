# -*- coding: utf-8 -*-
"""照片扫描与预处理（EXIF 校正、大图压缩、非 PPT 格式转 JPEG）。"""
from __future__ import annotations

import hashlib
import os
import re
from pathlib import Path
from typing import Dict, List, Tuple

from .config import IMAGE_EXTS
from .model import Photo, Record

# HEIC / HEIF（iPhone 默认格式）需要 pillow-heif 注册解码器才能被 PIL 打开。
# 依赖缺失时静默降级：其它格式照常，HEIC 会被跳过。
try:  # pragma: no cover - optional dependency
    from pillow_heif import register_heif_opener as _register_heif
    _register_heif()
    HEIF_OK = True
except Exception:  # pragma: no cover
    HEIF_OK = False

PPT_IMAGE_FORMATS = {"JPEG", "JPG", "PNG", "BMP", "GIF", "TIFF", "TIF", "WMF"}


def natural_key(text: str):
    import re
    return [int(t) if t.isdigit() else t.lower()
            for t in re.split(r"(\d+)", str(text))]


def read_image_size(path: Path) -> Tuple[int, int, str]:
    """返回 (宽, 高, 格式)，按 EXIF 方向校正。"""
    from PIL import Image, ImageOps

    with Image.open(path) as im:
        fmt = (im.format or "JPEG").upper()
        try:
            im2 = ImageOps.exif_transpose(im)
            w, h = im2.size
        except Exception:
            w, h = im.size
    return int(w), int(h), fmt


def read_taken(path: Path) -> str:
    """读取 EXIF 拍摄日期（DateTimeOriginal 优先），返回 YYYY-MM-DD。"""
    from PIL import Image

    try:
        with Image.open(path) as im:
            ex = im.getexif()
            raw = ""
            try:
                ifd = ex.get_ifd(0x8769)
                raw = ifd.get(36867) or ifd.get(36868) or ""
            except Exception:
                raw = ""
            raw = raw or ex.get(306) or ""
            if not raw:
                return ""
            raw = str(raw).strip()
            m = re.match(r"(\d{4})[:-](\d{2})[:-](\d{2})", raw)
            if m:
                return "%s-%s-%s" % m.groups()
    except Exception:
        return ""
    return ""


def get_image_files(folder: Path) -> List[Path]:
    """返回目录下按文件名自然排序的图片文件。"""
    out = []
    try:
        for p in sorted(folder.iterdir(), key=lambda x: natural_key(x.name)):
            if p.is_file() and p.suffix.lower() in IMAGE_EXTS:
                out.append(p)
    except OSError:
        pass
    return out


def _record_names(rel_parts: Tuple[str, ...]) -> Tuple[str, str, str]:
    n = len(rel_parts)
    if n <= 1:
        return "", "", (rel_parts[0] if rel_parts else "SN")
    if n == 2:
        return rel_parts[0], "", rel_parts[1]
    return rel_parts[0], rel_parts[1], rel_parts[2]


def scan_photos(root, progress=None) -> List[Record]:
    """扫描目录：任何“直接含图片”的目录算一个 SN 目录。
    层级 1：SN / 2：型号/SN / 3+：型号/项目/SN。"""
    root = Path(root)
    if not root.exists():
        return []
    records: List[Record] = []
    index: Dict[str, Record] = {}
    dirs = []
    for cur, subdirs, _files in os.walk(root):
        subdirs.sort(key=natural_key)
        cur_path = Path(cur)
        if get_image_files(cur_path):
            dirs.append(cur_path)
    total = len(dirs)
    for i, folder in enumerate(dirs):
        rel = folder.relative_to(root)
        product, project, sn = _record_names(tuple(rel.parts))
        photos: List[Photo] = []
        for f in get_image_files(folder):
            try:
                w, h, fmt = read_image_size(f)
                photos.append(Photo(path=f, width=w, height=h, fmt=fmt,
                                    taken=read_taken(f)))
            except Exception:
                continue
        if not photos:
            continue
        rec = index.get(sn)
        if rec is None:
            rec = Record(sn=sn, product=product, project=project,
                         folder=str(folder))
            index[sn] = rec
            records.append(rec)
        else:
            if not rec.product and product:
                rec.product = product
            if not rec.project and project:
                rec.project = project
            rec.folder = rec.folder or str(folder)
        rec.photos.extend(photos)
        if progress:
            progress(i + 1, total, folder.name)
    records.sort(key=lambda r: natural_key(r.sn))
    return records


class ImagePreparer:
    """按需压缩/转码，返回可直接插入 PPT 的图片路径。"""

    def __init__(self, cfg: dict, tmpdir: str):
        self.cfg = cfg
        self.tmpdir = Path(tmpdir)
        self.tmpdir.mkdir(parents=True, exist_ok=True)
        self._cache: Dict[str, str] = {}
        self.saved_bytes = 0

    def prepare(self, photo: Photo) -> str:
        key = str(photo.path)
        if key in self._cache:
            return self._cache[key]
        cfg = self.cfg
        compress = bool(cfg.get("compress", True))
        max_px = int(cfg.get("max_px", 2200) or 0)
        must_convert = photo.fmt not in PPT_IMAGE_FORMATS
        need = bool(max_px) and max(photo.width, photo.height) > max_px
        out = None
        if must_convert or (compress and need):
            out = self._reencode(photo, max_px if compress else 0)
        if out is None:
            out = key
        self._cache[key] = out
        return out

    def _reencode(self, photo: Photo, max_px: int) -> str:
        from PIL import Image, ImageOps

        cfg = self.cfg
        digest = hashlib.md5(str(photo.path).encode("utf-8", "ignore")).hexdigest()[:16]
        out = self.tmpdir / ("img_%s.jpg" % digest)
        if out.exists():
            return str(out)
        with Image.open(photo.path) as im:
            im = ImageOps.exif_transpose(im)
            if im.mode in ("RGBA", "LA", "P"):
                bg = Image.new("RGB", im.size, (255, 255, 255))
                im = im.convert("RGBA")
                bg.paste(im, mask=im.split()[-1])
                im = bg
            else:
                im = im.convert("RGB")
            if max_px and max(im.size) > max_px:
                ratio = max_px / float(max(im.size))
                size = (max(1, int(im.size[0] * ratio)), max(1, int(im.size[1] * ratio)))
                im = im.resize(size, Image.LANCZOS)
            im.save(out, "JPEG", quality=int(cfg.get("jpeg_quality", 88)),
                    optimize=True, progressive=True)
        before = photo.size_bytes
        after = out.stat().st_size
        if before > after:
            self.saved_bytes += before - after
        return str(out)
