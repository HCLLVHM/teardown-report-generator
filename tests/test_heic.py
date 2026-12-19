# -*- coding: utf-8 -*-
"""HEIC 支持回归：把真实 JPEG 转成 HEIC，走完整扫描 + 生成流程。"""
import shutil
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from core import photos, pipeline  # noqa: E402
from core.config import load_config  # noqa: E402

SRC = Path(r"E:\Python\拆机报告自动生成软件\软件\photo\Tito\ENV2\261102009-F85C2495417C0")
TMP = ROOT / "tests" / "tmp_heic"
OUT = ROOT / "tests" / "heic_out.pptx"


def main():
    from PIL import Image
    import pillow_heif

    print("pillow_heif ok, HEIF_OK =", photos.HEIF_OK)
    if TMP.exists():
        shutil.rmtree(TMP)
    sn_dir = TMP / "Tito" / "ENV2" / "SN-HEIC-001"
    sn_dir.mkdir(parents=True)
    jpgs = sorted(SRC.glob("*.jp*"))[:2]
    for i, jpg in enumerate(jpgs):
        with Image.open(jpg) as im:
            im = im.convert("RGB")
            im.thumbnail((1600, 1600))
            exif = im.getexif()
            h = pillow_heif.from_pillow(im)
            exif[0x0112] = 6 if i == 0 else 1
            h.save(sn_dir / ("IMG_HEIC_%d.heic" % (i + 1)), exif=exif.tobytes())
    print("heic files:", [p.name for p in sn_dir.iterdir()])
    for p in sn_dir.iterdir():
        print(" ", p.name, photos.read_image_size(p))

    cfg = load_config()
    cfg["_template_path"] = str(ROOT / "背景.pptx")
    loaded = pipeline.load_records(str(TMP), "", cfg)
    records = loaded["records"]
    print("stats:", loaded["stats"])
    print("records:", [(r.sn, len(r.photos), [ph.fmt for ph in r.photos]) for r in records])
    res = pipeline.generate(records, cfg, str(OUT))
    print("result:", res)
    assert res[0]["photos"] == 2, res
    assert OUT.exists() and OUT.stat().st_size > 100000
    print("HEIC OK")


if __name__ == "__main__":
    main()
