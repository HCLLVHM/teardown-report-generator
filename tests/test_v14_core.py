# -*- coding: utf-8 -*-
"""V1.4 核心回归测试：预检体检、磁盘缓存、分组输出、单图失败跳过、
模板样式渲染、输出占用与 CLI JSON/退出码。"""
import datetime
import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from PIL import Image
from openpyxl import Workbook
from pptx import Presentation

from core import config as cfgmod, health, photos as photos_mod, pipeline
from core import template as tplmod

APP = ROOT / "拆机报告生成器.py"
TPL = ROOT / "背景.pptx"


def make_jpg(path: Path, size=(800, 600), color=(120, 180, 220)):
    path.parent.mkdir(parents=True, exist_ok=True)
    im = Image.new("RGB", size, color)
    im.save(path, "JPEG", quality=90)


def write_excel(path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "SN_List"
    ws.append(["SN", "Model", "Project", "Test Date", "Customer", "Batch"])
    ws.append(["SN-A", "M1", "P1", datetime.datetime(2026, 12, 1, 9, 30), "ACME", "B1"])
    ws.append(["SN-A"])
    ws.append(["SN-B", "M1", "P1", "2026-12-03", "ACME", "B2"])
    ws.append(["", "M1"])
    ws.append(["SN-X", "M1", "P1", "2026-12-05", "ACME", "B9"])
    wb.save(path)


def base_cfg(cache_dir, **kw):
    cfg = cfgmod.load_config(None)
    cfg.update({
        "ui_lang": "zh", "report_lang": "zh",
        "template": str(TPL), "template_path": str(TPL), "_template_path": str(TPL),
        "cache_dir": str(cache_dir), "cache_enabled": True,
        "compress": True, "max_px": 300, "jpeg_quality": 88,
        "open_after": False,
    })
    cfg.update(kw)
    return cfg


def test_cli(photo, excel, tmp):
    dry = tmp / "cli_dry.pptx"
    cmd = [sys.executable, str(APP), "-i", str(photo), "-x", str(excel),
           "-o", str(dry), "-t", str(TPL), "--dry-run", "--json"]
    cp = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", timeout=120)
    assert cp.returncode == 0, (cp.returncode, cp.stdout, cp.stderr)
    payload = json.loads(cp.stdout.strip())
    assert payload["ok"] is True and payload["dry_run"] is True
    assert payload["records"] == 2 and payload["exit_code"] == 0
    assert not dry.exists()
    codes = {i["code"] for i in payload["issues"]}
    for need in ("bad_image", "duplicate_sn", "empty_folder",
                 "excel_missing_columns", "excel_duplicate_sn",
                 "excel_empty_sn_row", "excel_unmatched"):
        assert need in codes, (need, codes)

    # --json-out 落盘
    jout = tmp / "cli_result.json"
    out = tmp / "cli_out" / "deck.pptx"
    cmd = [sys.executable, str(APP), "-i", str(photo), "-x", str(excel),
           "-o", str(out), "-t", str(TPL), "--json", "--json-out", str(jout),
           "--group-by", "sn", "--no-compress"]
    cp = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", timeout=180)
    assert cp.returncode == 0, (cp.returncode, cp.stdout, cp.stderr)
    data = json.loads(cp.stdout.strip())
    assert data["ok"] is True and data["exit_code"] == 0
    assert data["group_by"] == "sn" and data["photos"] == 4 and data["sns"] == 2
    assert len(data["files"]) == 2 and data["failed_photos"] == []
    assert jout.exists() and json.loads(jout.read_text(encoding="utf-8"))["photos"] == 4
    for f in data["files"]:
        assert Path(f).exists()

    # 缺照片目录 / 空目录 / 输出占用 退出码
    miss = subprocess.run(
        [sys.executable, str(APP), "-i", str(tmp / "nope"), "-o", str(tmp / "x.pptx"),
         "-t", str(TPL), "--json", "--dry-run"],
        capture_output=True, text=True, encoding="utf-8", timeout=120)
    assert miss.returncode == 2, (miss.returncode, miss.stdout, miss.stderr)
    assert json.loads(miss.stdout.strip())["ok"] is False

    empty_photos = tmp / "empty_photos"
    empty_photos.mkdir()
    empty = subprocess.run(
        [sys.executable, str(APP), "-i", str(empty_photos), "-o", str(tmp / "e.pptx"),
         "-t", str(TPL), "--json", "--dry-run"],
        capture_output=True, text=True, encoding="utf-8", timeout=120)
    assert empty.returncode == 3, (empty.returncode, empty.stdout, empty.stderr)

    ver = subprocess.run([sys.executable, str(APP), "--version"],
                         capture_output=True, text=True, encoding="utf-8", timeout=60)
    assert ver.returncode == 0 and "1.4.0" in (ver.stdout + ver.stderr)

    lock_path = tmp / "locked.pptx"
    lock_path.write_bytes(b"x")
    import win32con
    import win32file
    handle = win32file.CreateFile(
        str(lock_path), win32con.GENERIC_READ | win32con.GENERIC_WRITE, 0, None,
        win32con.OPEN_ALWAYS, win32con.FILE_ATTRIBUTE_NORMAL, None)
    try:
        locked = subprocess.run(
            [sys.executable, str(APP), "-i", str(photo), "-x", str(excel),
             "-o", str(lock_path), "-t", str(TPL), "--json", "--no-compress"],
            capture_output=True, text=True, encoding="utf-8", timeout=120)
        assert locked.returncode == 4, (locked.returncode, locked.stdout, locked.stderr)
        lp = json.loads(locked.stdout.strip())
        assert lp["ok"] is False and lp["exit_code"] == 4
    finally:
        win32file.CloseHandle(handle)
    print("CLI OK")


def main():
    tmp = Path(tempfile.mkdtemp(prefix="v14_core_", dir=str(ROOT / "tests")))
    try:
        photo = tmp / "photos"
        make_jpg(photo / "M1" / "P1" / "SN-A" / "a1.jpg", color=(120, 180, 220))
        make_jpg(photo / "M1" / "P1" / "SN-A" / "a2.jpg", color=(180, 120, 220))
        make_jpg(photo / "M1" / "P1" / "SN-B" / "b1.jpg", color=(220, 180, 120))
        make_jpg(photo / "M2" / "P2" / "SN-A" / "dup1.jpg", color=(100, 200, 160))
        (photo / "M1" / "P1" / "SN-A" / "broken.jpg").write_bytes(b"not an image")
        (photo / "M3" / "P3" / "EMPTY").mkdir(parents=True)

        excel = tmp / "record.xlsx"
        write_excel(excel)

        cfg = base_cfg(tmp / "cache")
        out = tmp / "out.pptx"
        data, report = pipeline.prepare(str(photo), str(excel), cfg, str(out), str(TPL))
        records = data["records"]
        assert len(records) == 2
        assert sum(len(r.photos) for r in records) == 4
        rec_a = [r for r in records if r.sn == "SN-A"][0]
        rec_b = [r for r in records if r.sn == "SN-B"][0]
        assert rec_a.meta.get("test_date") == "2026-12-01"
        assert rec_b.meta.get("test_date") == "2026-12-03"
        assert rec_a.meta.get("customer") == "ACME"
        assert rec_a.meta.get("batch") == "B1"
        codes = {i["code"] for i in report["issues"]}
        for need in ("bad_image", "duplicate_sn", "empty_folder",
                     "excel_missing_columns", "excel_duplicate_sn",
                     "excel_empty_sn_row", "excel_unmatched"):
            assert need in codes, (need, codes)
        assert report["fatal"] is False
        assert report["errors"] >= 1 and report["warnings"] >= 3
        # 三语问题文本都带照片路径
        for lang in ("zh", "en", "vi"):
            bad = [i for i in report["issues"] if i["code"] == "bad_image"][0]
            txt = health.issue_text(lang, bad)
            assert "broken.jpg" in txt, txt
        ipath = health.write_issue_report(tmp / "issues.txt", report["issues"], "zh")
        itxt = Path(ipath).read_text(encoding="utf-8")
        assert "broken.jpg" in itxt and "重复 SN" in itxt

        # ---- 模板校验 ----
        tpl_ok = tplmod.validate_all(cfg, str(TPL))
        assert tpl_ok["ok"] is True and len(tpl_ok["style_checks"]) == 13
        bad_style = dict(cfg)
        bad_style.update({"accent_color": "red", "photos_per_page": 0,
                          "logo_path": str(tmp / "no_logo.png"), "font_name": ""})
        tpl_bad = tplmod.validate_all(bad_style, str(TPL))
        assert tpl_bad["ok"] is False
        bad_keys = {c["key"] for c in tpl_bad["style_errors"]}
        assert {"accent_color", "photos_per_page", "logo_path", "font_name"} <= bad_keys
        miss_tpl = tplmod.validate_all(cfg, str(tmp / "none.pptx"))
        assert miss_tpl["ok"] is False and miss_tpl["errors"]
        not_pptx = tmp / "fake.pptx"
        not_pptx.write_text("broken", encoding="utf-8")
        assert tplmod.validate_template(str(not_pptx))["ok"] is False

        # ---- 缓存 + 生成 ----
        results = pipeline.generate(records, cfg, str(out), issues=report["issues"])
        summary = pipeline.summarize(records, results)
        assert out.exists() and len(results) == 1
        assert summary["photos"] == 4 and summary["sns"] == 2
        assert summary["failures"] == [] and summary["pages"] >= 6
        assert results[0]["prepared"] == 4 and results[0]["cache_hits"] == 0
        cache_files = list((tmp / "cache").rglob("*.jpg"))
        assert len(cache_files) == 4
        out2 = tmp / "out2.pptx"
        results2 = pipeline.generate(records, cfg, str(out2))
        summary2 = pipeline.summarize(records, results2)
        assert summary2["cache_hits"] == 4 and summary2["photos"] == 4
        removed = photos_mod.clear_photo_cache(cfg)
        assert removed == 4 and not list((tmp / "cache").rglob("*.jpg"))
        print("CACHE OK")

        # ---- 单图失败跳过并继续 ----
        orig_prepare = photos_mod.ImagePreparer.prepare
        def flaky(self, photo_obj):
            if photo_obj.name == "b1.jpg":
                raise OSError("simulated decode failure")
            return orig_prepare(self, photo_obj)
        photos_mod.ImagePreparer.prepare = flaky
        try:
            out_fail = tmp / "out_fail.pptx"
            res_fail = pipeline.generate(records, cfg, str(out_fail))
            sum_fail = pipeline.summarize(records, res_fail)
            assert out_fail.exists()
            assert sum_fail["failures"], "expected failed photo records"
            assert all("b1.jpg" in str(x.get("path")) for x in sum_fail["failures"])
            assert sum_fail["photos"] == 3
            texts = []
            for slide in Presentation(str(out_fail)).slides:
                for shp in slide.shapes:
                    if getattr(shp, "has_text_frame", False):
                        texts.append(shp.text)
            assert any("图片无法显示" in t for t in texts)
        finally:
            photos_mod.ImagePreparer.prepare = orig_prepare
        print("FAIL-SKIP OK")

        # ---- 分组命名 ----
        gcfg = dict(cfg)
        gcfg["group_by"] = "sn"
        grp_out = tmp / "grp" / "deck.pptx"
        grp_res = pipeline.generate(records, gcfg, str(grp_out), mode="sn")
        assert len(grp_res) == 2
        grp_files = sorted(Path(x["file"]).name for x in grp_res)
        assert any("SN-A" in n for n in grp_files) and any("SN-B" in n for n in grp_files)
        for x in grp_res:
            assert Path(x["file"]).parent == (tmp / "grp" / "deck")
        ccfg = dict(cfg)
        ccfg["group_by"] = "customer"
        cust_res = pipeline.generate(records, ccfg, str(tmp / "cust" / "all.pptx"))
        assert len(cust_res) == 1
        assert Path(cust_res[0]["file"]).name == "Customer_ACME.pptx"
        for kind in ("project", "date", "batch"):
            labels = [name for name, _ in pipeline.group_records(
                records, {"group_by": kind, "ui_lang": "zh"})]
            if kind == "project":
                assert labels == ["P1"]
            elif kind == "date":
                assert len(labels) == 2 and all(d.startswith("2026-12-") for d in labels)
            else:
                assert labels == ["B1", "B2"]
        print("GROUP OK")

        # ---- 模板样式渲染 ----
        logo = tmp / "logo.png"
        Image.new("RGBA", (120, 48), (20, 130, 80, 255)).save(logo)
        scfg = base_cfg(tmp / "cache_style", compress=False)
        scfg.update({
            "ui_lang": "en", "report_lang": "en",
            "cover_title": "CUSTOM COVER", "cover_subtitle": "CUSTOM SUB",
            "header_text": "Custom Header", "footer_text": "Custom Footer",
            "logo_path": str(logo), "font_name": "Georgia",
            "font_name_cjk": "Microsoft YaHei", "title_font": 20,
            "caption_font": 9, "accent_color": "#FF0000",
            "text_color": "#112233", "muted_color": "#445566",
            "photos_per_page": 4, "include_issues": False,
        })
        style_out = tmp / "style.pptx"
        style_res = pipeline.generate(records, scfg, str(style_out))
        prs = Presentation(str(style_out))
        all_texts = []
        title_20_found = False
        all_colors = set()
        logo_bytes = logo.read_bytes()
        logo_found = False
        for slide in prs.slides:
            for shp in slide.shapes:
                if getattr(shp, "has_text_frame", False):
                    all_texts.append(shp.text)
                    for p in shp.text_frame.paragraphs:
                        for run in p.runs:
                            if run.text == "CUSTOM COVER":
                                assert run.font.name == "Georgia", run.font.name
                            if run.font.size is not None and run.font.size.pt == 20:
                                title_20_found = True
                            if run.text == "a1":
                                assert run.font.size is not None and run.font.size.pt == 9
                try:
                    all_colors.add(str(shp.fill.fore_color.rgb))
                except Exception:
                    pass
                try:
                    if shp.image.blob == logo_bytes:
                        logo_found = True
                except Exception:
                    pass
        joined = "\n".join(all_texts)
        for needle in ("CUSTOM COVER", "CUSTOM SUB", "Custom Header", "Custom Footer"):
            assert needle in joined, needle
        assert "FF0000" in all_colors, all_colors
        assert title_20_found, "page title font size 20 not applied"
        assert logo_found, "logo image not embedded"
        print("STYLE OK")

        # ---- 输出占用 ----
        lock_path = tmp / "locked2.pptx"
        lock_path.write_bytes(b"x")
        import win32con
        import win32file
        handle = win32file.CreateFile(
            str(lock_path), win32con.GENERIC_READ | win32con.GENERIC_WRITE, 0, None,
            win32con.OPEN_ALWAYS, win32con.FILE_ATTRIBUTE_NORMAL, None)
        try:
            check = health.check_output(str(lock_path), cfg)
            assert any(i["code"] == "output_locked" for i in check)
            try:
                pipeline.generate(records, cfg, str(lock_path))
                raise AssertionError("expected OutputLockedError")
            except pipeline.OutputLockedError:
                pass
        finally:
            win32file.CloseHandle(handle)
        print("LOCK OK")

        test_cli(photo, excel, tmp)
        print("V14 CORE OK")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    main()
