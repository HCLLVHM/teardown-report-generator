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


def scan_photos(root, progress=None, issues=None) -> List[Record]:
    """扫描目录：任何“直接含图片”的目录算一个 SN 目录。
    层级 1：SN / 2：型号/SN / 3+：型号/项目/SN。
    issues 若传入列表，会收集坏图/重复 SN/空目录等问题（不中断扫描）。"""
    root = Path(root)
    issues = issues if issues is not None else []
    if not root.exists() or not root.is_dir():
        issues.append({"code": "photo_root_missing", "severity": "error",
                       "path": str(root)})
        return []
    records: List[Record] = []
    index: Dict[str, Record] = {}
    dirs = []
    empty_dirs = []
    for cur, subdirs, _files in os.walk(root):
        subdirs.sort(key=natural_key)
        cur_path = Path(cur)
        subs = [d for d in subdirs if not d.startswith(".")]
        if get_image_files(cur_path):
            dirs.append(cur_path)
        elif not subs and cur_path != root and not cur_path.name.startswith("."):
            empty_dirs.append(cur_path)
    total = len(dirs)
    for i, folder in enumerate(dirs):
        rel = folder.relative_to(root)
        product, project, sn = _record_names(tuple(rel.parts))
        photos: List[Photo] = []
        raw_files = get_image_files(folder)
        for f in raw_files:
            try:
                w, h, fmt = read_image_size(f)
                photos.append(Photo(path=f, width=w, height=h, fmt=fmt,
                                    taken=read_taken(f)))
            except Exception as exc:
                code = ("heif_unsupported"
                        if f.suffix.lower() in (".heic", ".heif") and not HEIF_OK
                        else "bad_image")
                issues.append({"code": code, "severity": "error",
                               "path": str(f), "sn": sn,
                               "detail": str(exc)})
        if not photos:
            if raw_files:
                issues.append({"code": "no_valid_photos", "severity": "error",
                               "path": str(folder), "sn": sn})
            continue
        rec = index.get(sn)
        if rec is None:
            rec = Record(sn=sn, product=product, project=project,
                         folder=str(folder))
            index[sn] = rec
            records.append(rec)
            rec.sources = [str(folder)]
        else:
            prev_folder = rec.folder
            issues.append({"code": "duplicate_sn", "severity": "warning",
                           "path": str(folder), "sn": sn, "other": prev_folder})
            if (rec.product and product and rec.product != product) or (
                    rec.project and project and rec.project != project):
                issues.append({"code": "sn_conflict", "severity": "warning",
                               "path": str(folder), "sn": sn,
                               "other": "%s / %s" % (rec.product, rec.project)})
            if not rec.product and product:
                rec.product = product
            if not rec.project and project:
                rec.project = project
            rec.folder = rec.folder or str(folder)
            rec.sources.append(str(folder))
        rec.photos.extend(photos)
        if progress:
            progress(folder.name, int(15 * (i + 1) / max(1, total)))
    for d in empty_dirs:
        issues.append({"code": "empty_folder", "severity": "warning",
                       "path": str(d)})
    if not records and not any(i.get("code") in ("bad_image", "heif_unsupported",
                                                 "photo_root_missing")
                               for i in issues):
        issues.append({"code": "no_photos", "severity": "error",
                       "path": str(root)})
    records.sort(key=lambda r: natural_key(r.sn))
    return records


class ImagePreparer:
    """按需压缩/转码，返回可直接插入 PPT 的图片路径。
    开启 cache_enabled 时，压缩结果写入磁盘缓存（按源文件路径/大小/修改时间与
    压缩参数生成键），未变化的照片下次直接复用。"""

    def __init__(self, cfg: dict, tmpdir: str):
        self.cfg = cfg
        self.tmpdir = Path(tmpdir)
        self.tmpdir.mkdir(parents=True, exist_ok=True)
        self._cache: Dict[str, str] = {}
        self.saved_bytes = 0
        self.cache_hits = 0
        self.prepared = 0
        self.cache_dir = self._resolve_cache_dir(cfg, self.tmpdir)

    @staticmethod
    def _resolve_cache_dir(cfg: dict, tmpdir: Path) -> Path:
        if not cfg.get("cache_enabled", True):
            return tmpdir
        custom = str(cfg.get("cache_dir") or "").strip()
        if custom:
            return Path(custom)
        from .config import app_dir
        return app_dir() / "cache" / "photos"

    def _cache_key(self, photo: Photo, max_px: int, quality: int) -> str:
        try:
            st = photo.path.stat()
            stamp = "%d:%d" % (st.st_size, st.st_mtime_ns)
        except OSError:
            stamp = "0:0"
        raw = "|".join([
            "v2", str(photo.path.resolve()), stamp,
            str(photo.width), str(photo.height), photo.fmt,
            str(max_px), str(quality),
        ])
        return hashlib.sha1(raw.encode("utf-8", "ignore")).hexdigest()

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
        quality = int(cfg.get("jpeg_quality", 88))
        cache_root = self.cache_dir if self.cfg.get("cache_enabled", True) else None
        if cache_root is not None:
            key = self._cache_key(photo, max_px, quality)
            out = cache_root / key[:2] / ("%s.jpg" % key)
            if out.exists() and out.stat().st_size > 0:
                self.cache_hits += 1
                self.prepared += 1
                return str(out)
        else:
            digest = hashlib.md5(str(photo.path).encode("utf-8", "ignore")).hexdigest()[:16]
            out = self.tmpdir / ("img_%s.jpg" % digest)
            if out.exists():
                return str(out)
        try:
            out.parent.mkdir(parents=True, exist_ok=True)
        except OSError:
            digest = hashlib.md5(str(photo.path).encode("utf-8", "ignore")).hexdigest()[:16]
            out = self.tmpdir / ("img_%s.jpg" % digest)
            out.parent.mkdir(parents=True, exist_ok=True)
        tmp = out.with_name(out.name + ".part")
        try:
            self._write_jpeg(photo, tmp, max_px, quality, Image, ImageOps)
            os.replace(tmp, out)
        except Exception:
            try:
                tmp.unlink(missing_ok=True)
            except OSError:
                pass
            raise
        self.prepared += 1
        before = photo.size_bytes
        after = out.stat().st_size
        if before > after and out.parent != self.tmpdir:
            self.saved_bytes += before - after
        return str(out)

    @staticmethod
    def _write_jpeg(photo: Photo, out: Path, max_px: int, quality: int,
                    Image, ImageOps) -> None:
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
            im.save(out, "JPEG", quality=quality, optimize=True, progressive=True)


def clear_photo_cache(cfg: dict) -> int:
    """清空磁盘照片缓存，返回删除的文件数。"""
    import shutil
    cache = ImagePreparer._resolve_cache_dir(cfg, Path(cfg.get("cache_dir") or "."))
    try:
        cache = cache.resolve()
    except OSError:
        pass
    unsafe = {Path.home().resolve(), Path(cache.anchor), Path(__file__).resolve().parent.parent}
    if not cache.exists() or cache in unsafe:
        return 0
    count = 0
    try:
        for sub in cache.iterdir():
            if not sub.is_dir() or len(sub.name) != 2:
                continue
            for p in sub.glob("*.jpg"):
                try:
                    p.unlink()
                    count += 1
                except OSError:
                    pass
            try:
                sub.rmdir()
            except OSError:
                pass
    except OSError:
        pass
    return count
