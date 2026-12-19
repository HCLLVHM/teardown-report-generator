# -*- coding: utf-8 -*-
"""V1.4 界面回归测试：主按钮行为、分组选择、预检窗口、模板配置对话框、
自动保存与设置持久化、失败重试按钮、输出占用重选提示。"""
import importlib.util
import json
import shutil
import sys
import tempfile
import time
import tkinter as tk
from pathlib import Path
from tkinter import ttk

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
spec = importlib.util.spec_from_file_location("gen", str(ROOT / "拆机报告生成器.py"))
gen = importlib.util.module_from_spec(spec)
spec.loader.exec_module(gen)

PHOTO = Path(r"E:/Python/拆机报告自动生成软件/软件/photo")
EXCEL = ROOT / "tests" / "record_sample.xlsx"
TPL = ROOT / "背景.pptx"

errors = []
gen.messagebox.showerror = lambda *a, **k: errors.append(a)
gen.messagebox.showwarning = lambda *a, **k: None
gen.messagebox.showinfo = lambda *a, **k: None
ask_answer = {"v": False}
gen.messagebox.askyesno = lambda *a, **k: ask_answer["v"]


def wait_until(root, cond, seconds=180):
    end = time.time() + seconds
    while time.time() < end:
        root.update()
        if cond():
            return True
        time.sleep(0.05)
    return cond()


def walk(widget):
    yield widget
    for ch in widget.winfo_children():
        yield from walk(ch)


def main():
    tmp = Path(tempfile.mkdtemp(prefix="v14_gui_", dir=str(ROOT / "tests")))
    cfg_path = tmp / "cfg.json"
    cfg_path.write_text(json.dumps({
        "ui_lang": "zh", "report_lang": "zh", "compress": False,
        "open_after": False, "include_issues": False,
        "template_path": str(TPL), "cache_dir": str(tmp / "cache"),
    }, ensure_ascii=False), encoding="utf-8")
    root = tk.Tk()
    root.withdraw()
    app = gen.App(root, config_path=str(cfg_path))
    root.update()
    try:
        assert app.btn_start.cget("text") == app.tr("start")
        assert str(app.btn_open_report.cget("state")) == "disabled"
        assert str(app.btn_retry.cget("state")) == "disabled"
        assert app.var_group.get() == "single"

        # ---- 自动保存 ----
        app.var_customer.set("ACME_UI")
        app.var_compress.set(False)
        saved = wait_until(
            root,
            lambda: cfg_path.exists() and
            json.loads(cfg_path.read_text(encoding="utf-8")).get("customer") == "ACME_UI",
            seconds=5)
        assert saved, "autosave did not persist customer"
        print("AUTOSAVE OK")

        # ---- 分组下拉 ----
        app._group_combo.current(1)
        app._on_group_change()
        assert app.var_group.get() == "sn" and app.var_mode.get() == "per_sn"
        app._group_combo.current(0)
        app._on_group_change()
        assert app.var_group.get() == "single" and app.var_mode.get() == "single"
        print("GROUP UI OK")

        # ---- 预检窗口 ----
        app.var_photo.set(str(PHOTO))
        app.var_excel.set(str(EXCEL))
        app.preflight()
        assert str(app.btn_preflight.cget("state")) == "disabled"
        assert wait_until(
            root,
            lambda: str(app.btn_preflight.cget("state")) == "normal",
            seconds=90), "preflight did not finish"
        assert not errors, errors
        tops = [w for w in root.winfo_children() if isinstance(w, tk.Toplevel)]
        assert tops, "preflight window not opened"
        for t in tops:
            t.destroy()
        root.update()
        print("PREFLIGHT OK", app.var_status.get())

        # ---- 模板配置对话框 ----
        app.open_template_dialog()
        root.update()
        dlg = app._tpl_win
        assert dlg.winfo_exists()
        entries = [w for w in walk(dlg) if isinstance(w, ttk.Entry)]
        assert len(entries) == 13, len(entries)
        entries[0].delete(0, "end")
        entries[0].insert(0, "GUI CUSTOM COVER")
        buttons = [w for w in walk(dlg) if isinstance(w, ttk.Button)]
        by_text = {str(b.cget("text")): b for b in buttons}
        assert app.tr("tpl_check") in by_text
        by_text[app.tr("tpl_check")].invoke()
        root.update()
        texts = [w for w in walk(dlg) if isinstance(w, tk.Text)]
        assert texts, "template status box missing"
        st = texts[0].get("1.0", "end")
        assert app.tr("tpl_ok") in st or "✔" in st, st
        assert app.tr("tpl_save") in by_text
        by_text[app.tr("tpl_save")].invoke()
        root.update()
        assert app.cfg.get("cover_title") == "GUI CUSTOM COVER"
        assert app.tr("tpl_saved") in texts[0].get("1.0", "end")
        by_text[app.tr("tpl_close")].invoke()
        root.update()
        try:
            assert not dlg.winfo_exists()
        except tk.TclError:
            pass
        print("TEMPLATE DIALOG OK")

        # ---- 生成：主按钮不变成打开报告 ----
        out = tmp / "ui_out.pptx"
        app.var_output.set(str(out))
        app.var_open.set(False)
        app.start()
        assert app.running
        assert app.btn_start.cget("text") == app.tr("cancel")
        assert wait_until(root, lambda: not app.running, seconds=180)
        assert not errors, errors
        assert out.exists() and app._last_file
        assert app.btn_start.cget("text") == app.tr("start")
        assert str(app.btn_open_report.cget("state")) == "normal"
        assert str(app.btn_preflight.cget("state")) == "normal"
        print("GENERATE UI OK", app.var_status.get())

        # ---- 重试失败项（按钮手动启用，验证流程不卡死）----
        assert app._retry_state is not None
        app.btn_retry.configure(state="normal")
        app.retry_failed()
        assert app.running
        assert app.btn_start.cget("text") == app.tr("cancel")
        assert wait_until(root, lambda: not app.running, seconds=180)
        assert not errors, errors
        assert app.btn_start.cget("text") == app.tr("start")
        assert str(app.btn_open_report.cget("state")) == "normal"
        print("RETRY UI OK")

        # ---- 输出占用 -> 询问重选路径 ----
        called = {"browse": False}
        ask_answer["v"] = True
        app._browse_output = lambda: called.__setitem__("browse", True)
        assert not errors
        app._on_error("locked test", locked=True)
        assert called["browse"] is True
        assert errors, "error dialog should be shown"
        print("LOCKED RELOCATE OK")

        # ---- 关闭后重新打开，检查设置持久化 ----
        app._on_close()
    finally:
        try:
            root.destroy()
        except Exception:
            pass

    root2 = tk.Tk()
    root2.withdraw()
    app2 = gen.App(root2, config_path=str(cfg_path))
    root2.update()
    try:
        assert app2.var_customer.get() == "ACME_UI", app2.var_customer.get()
        assert app2.var_compress.get() is False
        assert app2.cfg.get("cover_title") == "GUI CUSTOM COVER", app2.cfg.get("cover_title")
        assert app2.var_output.get().endswith("ui_out.pptx"), app2.var_output.get()
        print("PERSIST OK")
        app2._on_close()
    finally:
        try:
            root2.destroy()
        except Exception:
            pass
        shutil.rmtree(tmp, ignore_errors=True)
    print("V14 GUI OK")


if __name__ == "__main__":
    main()
