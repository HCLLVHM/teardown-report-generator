# -*- coding: utf-8 -*-
"""HEIC 支持回归：用合成图生成 HEIC，走完整扫描 + 生成流程。"""
import shutil
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from core import photos, pipeline  # noqa: E402
from core.config import load_config  # noqa: E402

TMP = ROOT / "tests" / "tmp_heic"
OUT = ROOT / "tests" / "heic_out.pptx"


def make_demo_image(index):
    from PIL import Image, ImageDraw

    im = Image.new("RGB", (1600, 1000), (32, 122, 96))
    d = ImageDraw.Draw(im)
    cx, cy = 800, 460
    d.ellipse((cx - 260, cy - 260, cx + 260, cy + 260), fill=(232, 236, 240), outline=(60, 70, 80), width=8)
    d.ellipse((cx - 70, cy - 70, cx + 70, cy + 70), fill=(20, 30, 40))
    d.rectangle((cx - 420, 60, cx + 420, 130), fill=(18, 30, 42))
    d.text((cx - 400, 78), "DEMO | synthetic illustration | HEIC %d" % (index + 1), fill=(255, 255, 255))
    return im


def main():
    from PIL import Image  # noqa: F401
    import pillow_heif

    print("pillow_heif ok, HEIF_OK =", photos.HEIF_OK)
    if TMP.exists():
        shutil.rmtree(TMP)
    sn_dir = TMP / "Demo Speaker" / "DEMO" / "SN-HEIC-001"
    sn_dir.mkdir(parents=True)
    for i in range(2):
        im = make_demo_image(i)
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
    assert OUT.exists() and OUT.stat().st_size > 20000
    print("HEIC OK")


if __name__ == "__main__":
    main()
