# -*- coding: utf-8 -*-
from pathlib import Path
import pymupdf
pdf = Path(__file__).resolve().parent.parent / "docs" / "使用手册.pdf"
out = pdf.parent / "manual_preview"
out.mkdir(parents=True, exist_ok=True)
for old in out.glob("*.png"):
    old.unlink()
doc = pymupdf.open(pdf)
for i, page in enumerate(doc, start=1):
    pix = page.get_pixmap(dpi=96)
    pix.save(str(out / ("p%02d.png" % i)))
print("pages", len(doc), "->", out)
