# -*- coding: utf-8 -*-
import sys
import win32com.client as win32
from pathlib import Path

docx = Path(__file__).resolve().parent.parent / "docs" / "使用手册.docx"
pdf = docx.with_suffix(".pdf")
if not docx.exists():
    sys.exit("missing " + str(docx))
word = win32.DispatchEx("Word.Application")
word.Visible = False
word.DisplayAlerts = 0
try:
    print("word started", flush=True)
    d = word.Documents.Open(str(docx), ReadOnly=True, AddToRecentFiles=False)
    print("opened", flush=True)
    d.SaveAs2(str(pdf), FileFormat=17)
    print("pages", d.ComputeStatistics(2), flush=True)
    d.Close(False)
finally:
    word.Quit()
print("pdf", pdf.exists(), pdf.stat().st_size if pdf.exists() else 0)
