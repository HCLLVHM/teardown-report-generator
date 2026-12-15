# -*- coding: utf-8 -*-
"""用 PowerPoint COM 把 pptx 导出为逐页 PNG，便于目视检查版式。用法: py -3 export_png.py out.pptx render_dir"""
import os, sys, glob
import win32com.client

src = os.path.abspath(sys.argv[1])
out = os.path.abspath(sys.argv[2])
os.makedirs(out, exist_ok=True)
for f in set(glob.glob(os.path.join(out, '*.PNG')) + glob.glob(os.path.join(out, '*.png'))):
    try:
        os.remove(f)
    except OSError:
        pass
app = win32com.client.Dispatch("PowerPoint.Application")
try:
    pres = app.Presentations.Open(src, WithWindow=False, ReadOnly=True)
    print('slides', pres.Slides.Count)
    pres.Export(out, "PNG", 1600, 900)
    pres.Close()
finally:
    app.Quit()
for f in sorted(glob.glob(os.path.join(out, '*'))):
    print(os.path.basename(f), os.path.getsize(f))