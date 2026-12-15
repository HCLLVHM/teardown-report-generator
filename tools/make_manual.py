# -*- coding: utf-8 -*-
"""Generate the illustrated user manual (DOCX) for 拆机报告生成器 v1.3.0."""
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
SHOTS = ROOT / "docs" / "shots"
PUB = ROOT / "docs" / "report"
VERSION = "1.3.0"
OUT = ROOT / "docs" / "使用手册.docx"

ACCENT = RGBColor(0x2E, 0x6B, 0xE6)
DARK = RGBColor(0x1F, 0x29, 0x37)
GRAY = RGBColor(0x6B, 0x72, 0x80)
LIGHT = "F3F5F9"


def set_cell_bg(cell, hex_color):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tc_pr.append(shd)


def set_par_shading(par, hex_color):
    p_pr = par._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    p_pr.append(shd)


def add_page_number(par):
    run = par.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = "PAGE"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_end)


def set_run_font(run, name="Microsoft YaHei", size=None, bold=None, color=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color


def style_document(doc):
    normal = doc.styles["Normal"]
    normal.font.name = "Microsoft YaHei"
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = DARK
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    fmt = normal.paragraph_format
    fmt.line_spacing = 1.45
    fmt.space_after = Pt(6)

    for name, size, color, before, after in (
        ("Heading 1", 17, ACCENT, 6, 10),
        ("Heading 2", 12.5, DARK, 12, 6),
        ("Heading 3", 11, DARK, 8, 4),
    ):
        st = doc.styles[name]
        st.font.name = "Microsoft YaHei"
        st.element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = color
        st.paragraph_format.space_before = Pt(before)
        st.paragraph_format.space_after = Pt(after)
        st.paragraph_format.keep_with_next = True
        if name == "Heading 1":
            st.paragraph_format.page_break_before = True


def page_setup(doc):
    sec = doc.sections[0]
    sec.page_width = Cm(21)
    sec.page_height = Cm(29.7)
    sec.left_margin = Cm(2.2)
    sec.right_margin = Cm(2.2)
    sec.top_margin = Cm(2.2)
    sec.bottom_margin = Cm(2.0)

    header = sec.header.paragraphs[0]
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = header.add_run("拆机报告生成器 · 使用手册 v%s" % VERSION)
    set_run_font(run, size=8, color=GRAY)

    footer = sec.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = footer.add_run("拆机报告生成器 v%s · 开源版　|　" % VERSION)
    set_run_font(run, size=8, color=GRAY)
    add_page_number(footer)


def para(doc, text="", size=10.5, bold=False, color=None, align=None,
         space_after=6, indent=0, style=None):
    p = doc.add_paragraph(style=style)
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    if indent:
        p.paragraph_format.left_indent = Cm(indent)
    if text:
        run = p.add_run(text)
        set_run_font(run, size=size, bold=bold, color=color)
    return p


def bullet(doc, text, size=10.5):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(3)
    run = p.add_run(text)
    set_run_font(run, size=size)
    return p


def numbered(doc, text, size=10.5):
    p = doc.add_paragraph(style="List Number")
    p.paragraph_format.space_after = Pt(3)
    run = p.add_run(text)
    set_run_font(run, size=size)
    return p


def code_block(doc, lines):
    for i, line in enumerate(lines):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.left_indent = Cm(0.4)
        p.paragraph_format.line_spacing = 1.15
        set_par_shading(p, LIGHT)
        run = p.add_run(line)
        set_run_font(run, name="Consolas", size=9, color=DARK)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def caption(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(12)
    run = p.add_run(text)
    set_run_font(run, size=8.5, color=GRAY)
    return p


def picture(doc, path, width_cm=16.0, note=None):
    path = Path(path)
    if not path.exists():
        para(doc, "[缺少图片：%s]" % path.name, color=GRAY)
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(3)
    p.add_run().add_picture(str(path), width=Cm(width_cm))
    if note:
        caption(doc, note)


def keep_together(t):
    rows = t.rows
    for idx, row in enumerate(rows):
        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(r'<w:cantSplit %s/>' % nsdecls("w")))
        if idx < len(rows) - 1:
            for cell in row.cells:
                for p in cell.paragraphs:
                    p.paragraph_format.keep_with_next = True


def table(doc, headers, rows, widths=None, font_size=9.5):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0].cells
    for i, text in enumerate(headers):
        hdr[i].text = ""
        set_cell_bg(hdr[i], "2E6BE6")
        p = hdr[i].paragraphs[0]
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(text)
        set_run_font(run, size=font_size, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
    for row in rows:
        cells = t.add_row().cells
        for i, text in enumerate(row):
            cells[i].text = ""
            p = cells[i].paragraphs[0]
            p.paragraph_format.space_after = Pt(2)
            run = p.add_run(str(text))
            set_run_font(run, size=font_size, color=DARK)
    if widths:
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)
    keep_together(t)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def h1(doc, text):
    h = doc.add_heading(text, level=1)
    h.paragraph_format.page_break_before = True
    return h


def h2(doc, text):
    return doc.add_heading(text, level=2)


def cover(doc):
    for _ in range(2):
        doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run("拆机报告生成器")
    set_run_font(run, size=34, bold=True, color=DARK)

    p = doc.add_paragraph()
    run = p.add_run("使用手册（图文版）")
    set_run_font(run, size=20, bold=True, color=ACCENT)

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    run = p.add_run("把拆机照片和记录表，自动排成一份可直接交付的 PPT 报告")
    set_run_font(run, size=11.5, color=GRAY)

    doc.add_paragraph()
    picture(doc, SHOTS / "ui-main-zh.png", width_cm=12.0)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("v%s　|　Windows 10 / 11　|　中文 / English / Tiếng Việt" % VERSION)
    set_run_font(run, size=9.5, color=GRAY)


def toc(doc):
    doc.add_heading("目录", level=1)
    items = [
        ("1", "三分钟上手"),
        ("2", "照片怎么放"),
        ("3", "记录表怎么填"),
        ("4", "报告设置详解"),
        ("5", "生成、停止与打开结果"),
        ("6", "报告长什么样"),
        ("7", "界面语言与报告语言"),
        ("8", "常见问题"),
        ("9", "程序内帮助、文件清单与版本"),
    ]
    for num, title in items:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(8)
        run = p.add_run("  %s.  %s" % (num, title))
        set_run_font(run, size=11.5, color=DARK)


def chapter_quick_start(doc):
    doc.add_heading("1  三分钟上手", level=1)
    para(doc, "程序只有三步：选照片文件夹 → （可选）选记录表 → 点「生成报告」。"
              "其余设置都已给出默认值，第一次使用不需要改任何选项。")

    numbered(doc, "点右上角「界面语言」选择中文、English 或 Tiếng Việt；")
    numbered(doc, "在「① 照片文件夹」点「浏览…」选中放照片的根目录，程序会立刻显示识别到的 SN 数量和照片总数；")
    numbered(doc, "需要带 SN 信息、测试结论或 BOM 时，在「更多设置 → 报告信息 → 记录表」选 Excel；")
    numbered(doc, "在「② 报告设置」确认输出方式、报告语言和每页照片数（默认 12 张）；")
    numbered(doc, "点蓝色「生成报告」，日志区会滚动显示进度，完成后按钮变成「打开报告」。")

    picture(doc, SHOTS / "ui-main-zh.png", 11.6,
            "图 1-1　主界面：① 照片文件夹　② 报告设置　③ 运行日志　④ 操作按钮")

    h2(doc, "生成过程中的界面")
    para(doc, "生成时主按钮变为「停止」，可以随时中断；中断不会破坏已生成的旧报告。"
              "日志会逐条写出每页的处理情况，进度条同时显示总体进度。")
    picture(doc, SHOTS / "ui-done-zh.png", 11.6,
            "图 1-2　完成状态：按钮变为「打开报告」，状态栏显示页数、照片数和 SN 数")

    h2(doc, "生成结果在哪里")
    para(doc, "默认输出到程序目录下的 Tear_down_record_output.pptx；也可以在「更多设置 → 输出文件」里改成任意路径。"
              "选择「每个 SN 一份」时，会在输出文件所在目录下建立同名文件夹，每个 SN 一个 .pptx。")


def chapter_photos(doc):
    doc.add_heading("2  照片怎么放", level=1)
    para(doc, "程序不要求固定的层级数量：任何「直接包含照片的文件夹」都会被当作一个 SN。"
              "文件夹层级越完整，报告里自动带出的信息越多。")
    h2(doc, "三种写法都支持")
    code_block(doc, [
        "照片根目录/",
        "└─ 型号 / 测试项目 / SN码 / 照片        ← 推荐，自动带出型号与项目",
        "   └─ 型号 / SN码 / 照片",
        "      └─ SN码 / 照片",
    ])
    para(doc, "例如示例数据：examples/demo-photos/Demo Speaker/DEMO/DEMO-2026-0001/IMG_0001.jpg …，"
              "程序识别为型号 Demo Speaker、项目 DEMO、SN DEMO-2026-0001。")

    h2(doc, "照片格式与方向")
    bullet(doc, "支持 JPG、JPEG、PNG、BMP、GIF、TIFF、WEBP，以及 iPhone 默认的 HEIC / HEIF；")
    bullet(doc, "HEIC 会自动转成 JPEG 再放入 PPT，无需先手动转换；")
    bullet(doc, "手机照片常见的 EXIF 旋转会自动校正，不会出现横躺或倒置；")
    bullet(doc, "同一 SN 目录下的照片按文件名自然排序（IMG_2 排在 IMG_10 前面）。")

    h2(doc, "照片页怎么排")
    para(doc, "「自动」模式按每页张数和照片横竖比例挑格子，平均分页（13 张、上限 12 → 7 + 6）；"
              "「手动」模式固定列 × 行，适合模板要求严格统一的场合。")
    table(doc, ["一页张数", "格子", "一页张数", "格子"], [
        ["1", "1 × 1", "6", "3 × 2"],
        ["2", "2 × 1", "8", "4 × 2"],
        ["3", "3 × 1", "12", "6 × 2（默认）"],
        ["4", "2 × 2", "16", "8 × 2"],
    ], widths=[3.4, 3.0, 3.4, 4.4])
    para(doc, "上限可在「每页照片上限」里改为 6 / 9 / 12 / 16；超过上限自动分成多页。", color=GRAY)

def chapter_excel(doc):
    doc.add_heading("3  记录表怎么填", level=1)
    para(doc, "记录表是可选输入：不放记录表也能生成报告，只是封面、SN 清单和明细页会少一些字段。"
              "程序自带模板「模板\拆机报告记录模板.xlsx」，直接在里面填写即可。")
    picture(doc, SHOTS / "excel-a.png", 16.4,
            "图 3-1　SN_List 左半：SN、型号、项目、项目号、P/N")
    picture(doc, SHOTS / "excel-b.png", 15.8,
            "图 3-2　SN_List 右半：批次、阶段、测试日期、测试人、结论、客户、报告编号、问题")

    h2(doc, "三张表各管什么")
    table(doc, ["工作表", "用途", "必备列"], [
        ["SN_List", "每个 SN 的基本信息与结论", "SN"],
        ["Teardown_Record", "拆机步骤、发现与备注", "SN、Item、Detail"],
        ["BOM", "物料清单", "SN、RefDes、Description、Part Number"],
    ], widths=[3.4, 7.4, 6.0])
    para(doc, "SN_List 还支持 Model、Project、Project No.、P/N、Batch、Stage、Test Date、Tester、"
              "Result、Customer、Report No.、Issue 等列；没有的列留空即可，报告里也不会显示空字段。")

    h2(doc, "表头可以用中文、英文或越南文")
    para(doc, "程序在前 10 行内自动寻找表头，并把常见写法映射到同一字段，例如：")
    table(doc, ["字段", "可用的表头写法（示例）"], [
        ["SN", "SN / S/N / Serial Number / 序列号 / Số Serial"],
        ["Model", "Model / 型号 / Kiểu máy"],
        ["Project", "Project / 项目 / Dự án"],
        ["Tester", "Tester / 测试人 / Người test"],
        ["Result", "Result / 结论 / Kết quả"],
        ["BOM 料号", "Part Number / P/N / 料号 / Mã linh kiện"],
    ], widths=[3.2, 12.8])
    para(doc, "表头行不必在第一行，前面可以有标题行；程序会在前 10 行里挑命中最多的一行作为表头。", color=GRAY)

    h2(doc, "SN 匹配规则")
    numbered(doc, "先按 SN 精确匹配（区分大小写不重要，空格和横线会被忽略）；")
    numbered(doc, "再按去除符号后的归一化 SN 匹配；")
    numbered(doc, "最后尝试包含匹配（记录表里的 SN 包含目录名，或反之）。")
    para(doc, "匹配不到记录表的 SN 不会报错，只是不带记录表信息；日志里会显示匹配到的数量。")

    h2(doc, "报告编号规则")
    para(doc, "在「更多设置 → 报告编号规则」里填写模板，程序按顺序套用。支持以下占位符：")
    table(doc, ["占位符", "含义", "示例"], [
        ["{date}", "生成日期", "2026-12-09"],
        ["{yyyymmdd}", "8 位日期", "20261209"],
        ["{project}", "项目名", "DEMO"],
        ["{model}", "型号", "Demo Speaker"],
        ["{customer}", "客户", "Demo Customer"],
        ["{sn}", "SN", "DEMO-2026-0001"],
        ["{seq}", "流水号", "7"],
        ["{seq:03d}", "三位流水号", "007"],
    ], widths=[3.4, 5.0, 8.4])
    para(doc, "默认规则 TR-{yyyymmdd}-{seq:03d} 生成 TR-20261209-001 这样的编号；"
              "流水号从「起始序号」开始，逐个 SN 递增。记录表里已填 Report No. 时以记录表为准。")


def chapter_settings(doc):
    doc.add_heading("4  报告设置详解", level=1)
    para(doc, "日常使用只需要默认值。需要统一报告编号、固定测试人或更换模板时，展开「更多设置」。")
    picture(doc, SHOTS / "ui-settings-zh.png", 11.6,
            "图 4-1　展开「更多设置」后的报告信息区")

    table(doc, ["设置项", "说明"], [
        ["客户 / 测试人", "留空则使用记录表里的值；记录表没有时保持空白，不会写占位文字"],
        ["起始序号", "报告编号里 {seq} 的起始值，批量生成时按 SN 顺序递增"],
        ["报告编号规则", "占位符组合，例如 TR-{project}-{yyyymmdd}-{seq:03d}"],
        ["记录表", "选择 .xlsx / .xlsm / .csv；点「不使用记录表」可清除"],
        ["PPT 模板", "默认使用程序目录的 背景.pptx；换模板时保持同名版式即可"],
        ["输出文件", "合并模式的 .pptx 路径；每个 SN 一份时用作文件夹名"],
    ], widths=[3.6, 12.4])

    h2(doc, "输出方式")
    bullet(doc, "合并为一个 PPT（推荐）：所有 SN 在同一个文件里，便于整体交付；")
    bullet(doc, "每个 SN 一份：每个 SN 单独一个 .pptx，适合按机器分发或归档。")

    h2(doc, "页面开关")
    table(doc, ["开关", "默认", "说明"], [
        ["封面页", "开", "报告标题、型号项目、编号、客户、测试人、数量统计"],
        ["SN 清单页", "开", "所有 SN 一页汇总，超过 12 行自动分页"],
        ["SN 明细页", "开", "每个 SN 一页，左信息右首图"],
        ["BOM 页", "开", "仅在记录表提供 BOM 时生成"],
        ["显示照片文件名", "开", "照片下方显示 IMG_xxxx 文件名，方便对照原始照片"],
        ["压缩大图", "开", "长边超过 2200 像素时压缩为 JPEG，显著减小文件体积"],
        ["完成后打开输出目录", "关", "生成结束自动打开资源管理器"],
    ], widths=[4.4, 2.2, 9.4])
    para(doc, "页面顺序：封面 → SN 清单 → 每个 SN（明细 → 拆机记录 → BOM → 照片页）。"
              "缺少数据的页面会自动跳过。", color=GRAY)

def chapter_generate(doc):
    doc.add_heading("5  生成、停止与打开结果", level=1)
    h2(doc, "进度与日志")
    para(doc, "生成在后台线程执行，界面不会卡住；日志逐条显示当前处理的 SN、页数和压缩结果，"
              "状态栏同步显示「完成：10 页 · 24 张照片 · 3 个 SN」。")
    h2(doc, "中途停止")
    para(doc, "点「停止」会在当前照片处理完后中断，已写出的临时文件会被清理，不会留下半个报告。"
              "再次点击「生成报告」即可重新开始。")
    h2(doc, "打开结果")
    para(doc, "生成成功后主按钮变为「打开报告」，直接打开刚生成的 PPT；"
              "「打开输出目录」则定位到输出文件所在文件夹，方便拷贝或改名。")
    h2(doc, "输出文件的结构")
    code_block(doc, [
        "examples/",
        "├─ demo-report.pptx      合并模式：全部 SN 在一个文件",
        "└─ demo-report/          每个 SN 一份：同名文件夹",
        "   ├─ DEMO-2026-0001.pptx",
        "   ├─ DEMO-2026-0002.pptx",
        "   └─ DEMO-2026-0003.pptx",
    ])
    para(doc, "合并模式下页码是全局连续的；每个 SN 一份时，每份都从 1 开始编号，便于单独归档。")

    h2(doc, "出错时")
    para(doc, "常见提示都在对话框里给出原因，例如模板文件被占用、照片目录为空、记录表格式不认识等。"
              "日志区会保留最后一次运行的完整记录，便于排查。")
    para(doc, "速度参考：本机 24 张演示图压缩后生成 10 页报告约数秒；"
              "关闭「压缩大图」会更快，但文件体积也会大很多。", color=GRAY)


def chapter_examples(doc):
    doc.add_heading("6  报告长什么样", level=1)
    para(doc, "以下页面来自 examples/demo-report.pptx（3 个 SN、24 张照片、英文报告，全部为合成演示数据）。")

    picture(doc, PUB / "效果-封面.png", 16.4, "图 6-1　封面：型号与项目、报告编号、客户、测试人、SN 与照片统计")
    picture(doc, PUB / "效果-SN清单.png", 16.4, "图 6-2　SN 清单：一页汇总所有 SN 的关键字段，结论用颜色区分")
    picture(doc, PUB / "效果-SN明细.png", 16.4, "图 6-3　SN 明细：左侧信息字段，右侧首图预览")
    picture(doc, PUB / "效果-拆机记录.png", 16.4, "图 6-4　拆机记录：来自 Teardown_Record 表的步骤与备注")
    picture(doc, PUB / "效果-BOM.png", 16.4, "图 6-5　BOM：仅在记录表提供物料清单时生成")
    picture(doc, PUB / "效果-照片页.png", 16.4, "图 6-6　照片页：8 张照片按 4 × 2 网格排布，照片下方可显示文件名")
    para(doc, "所有页面都继承模板 背景.pptx 的母版版式（顶部信息栏等装饰），"
              "页码放在标题行右侧，不会与母版元素重叠。", color=GRAY)


def chapter_language(doc):
    doc.add_heading("7  界面语言与报告语言", level=1)
    para(doc, "两者相互独立：界面语言决定按钮和提示文字，报告语言决定 PPT 里的标题与字段名。"
              "现场工程师可以用中文界面，同时输出英文报告。")
    picture(doc, SHOTS / "ui-main-en.png", 11.6, "图 7-1　English 界面：同一套功能，按钮与提示全部切换")
    table(doc, ["语言", "界面", "报告"], [
        ["中文", "✓", "✓（字段名用中文）"],
        ["English", "✓", "✓（默认）"],
        ["Tiếng Việt", "✓", "✓（字段名用越南文）"],
    ], widths=[4.0, 3.0, 7.4])
    para(doc, "报告默认英文：封面标题 Tear down record for …，字段名 Model / Project / SN / Result 等；"
              "越南语界面适合越南厂区，报告仍可保持英文交付。", color=GRAY)


def chapter_faq(doc):
    doc.add_heading("8  常见问题", level=1)
    rows = [
        ["双击 exe 没反应 / 报缺少 DLL", "确认是 64 位 Windows 10 或 11；若使用单文件 exe，请放到有写入权限的目录（不要放在 C:/Program Files 下直接运行）；源码运行需 Python 3.9+。"],
        ["生成很慢", "主要是 JPEG 压缩和大图解码。可在「更多设置」关闭「压缩大图」，或把「每页照片上限」调大减少页数。"],
        ["照片显示不全 / 被裁切", "程序按等比缩放并居中，不会裁掉内容；如果照片比例极端，可在「照片排版」改用手动格子。"],
        ["HEIC 照片放不进去", "确认程序版本为 1.2.0 及以上；1.2.0 起内置 HEIC 解码，无需安装其它软件。"],
        ["记录表的 SN 没匹配上", "检查 SN 是否与文件夹名一致（横线、空格会被忽略）；日志会显示匹配到的数量。"],
        ["报告里没有 BOM 页", "BOM 页只在记录表含 BOM 工作表且有该 SN 的行时生成。"],
        ["想换自定义模板", "把新模板放到程序目录并命名为 背景.pptx，或在「更多设置 → PPT 模板」指定路径；模板首页的版式会被沿用。"],
        ["报告编号重复", "调大「起始序号」，或在记录表 SN_List 的 Report No. 列直接填写固定编号。"],
        ["文件太大发不出去", "保持「压缩大图」开启；仍偏大时可把「每页照片上限」调大，页数减少后体积也会下降。"],
        ["杀毒软件拦截", "若使用 Nuitka 打包的单文件 exe，首次运行可能被启发式拦截，加入信任即可；从源码运行不受影响。"],
    ]
    table(doc, ["问题", "处理办法"], rows, widths=[5.0, 11.0])


def chapter_files(doc):
    doc.add_heading("9  程序内帮助、文件清单与版本", level=1)
    h2(doc, "程序内帮助")
    para(doc, "任何时候按 F1 或点「使用说明」都能打开内置帮助窗口，内容与本手册一致，"
              "并会跟随界面语言切换。")
    picture(doc, SHOTS / "ui-help-zh.png", 10.5, "图 9-1　程序内帮助窗口（可滚动）")

    h2(doc, "运行环境")
    table(doc, ["项目", "内容"], [
        ["版本", "v%s（2026-12）" % VERSION],
        ["适用系统", "Windows 10 / 11（64 位）"],
        ["运行环境", "Python 3.9+（依赖见 requirements.txt）；查看 .pptx 需要 PowerPoint 或兼容软件"],
        ["支持语言", "界面：中文 / English / Tiếng Việt；报告：英文（可切中文、越南文）"],
        ["照片格式", "JPG / JPEG / PNG / BMP / GIF / TIFF / WEBP / HEIC（自动转换）"],
    ], widths=[3.2, 12.8])

    h2(doc, "仓库文件清单")
    table(doc, ["文件", "说明"], [
        ["拆机报告生成器.py / core/", "图形界面主程序与核心逻辑源码"],
        ["背景.pptx", "默认 PPT 模板（极简版式，可替换为自有模板）"],
        ["模板/拆机报告记录模板.xlsx", "记录表模板（SN_List / Teardown_Record / BOM / 说明）"],
        ["examples/", "合成演示照片、演示记录表与示例报告"],
        ["使用说明.md", "文字版说明，适合打印或贴到工位"],
        ["docs/使用手册.docx", "本图文手册"],
        ["docs/report/*.png", "报告页面效果图"],
        ["docs/shots/*.png", "程序界面截图（主界面、更多设置、完成态、帮助、英文界面）"],
    ], widths=[6.0, 10.0])

    h2(doc, "版本记录")
    table(doc, ["版本", "日期", "主要内容"], [
        ["1.0.0", "2026-12", "照片目录扫描、四层目录、合并输出、12 张/页"],
        ["1.1.0", "2026-12", "记录表接入、动态网格、封面与明细自适应、三语界面"],
        ["1.1.1", "2026-12", "修正记录表匹配与页脚版本号"],
        ["1.2.0", "2026-12", "界面重排与高 DPI 适配、HEIC 自动转换、单文件 exe、图文手册"],
        ["1.3.0", "2026-12", "界面与日志三语化、记录表日期与部分 SN 匹配、EXIF 日期回填、每个 SN 一份按文件夹输出"],
    ], widths=[2.6, 2.8, 10.6])

    para(doc, "本手册对应 拆机报告生成器 v%s。文档与程序不一致时，以程序内帮助为准。" % VERSION,
         color=GRAY, size=9)


def main():
    doc = Document()
    style_document(doc)
    page_setup(doc)
    doc.core_properties.title = "拆机报告生成器 使用手册 v%s" % VERSION
    doc.core_properties.author = "HCLStudio"
    doc.core_properties.subject = "Teardown Report Generator manual"

    cover(doc)
    toc(doc)
    chapter_quick_start(doc)
    chapter_photos(doc)
    chapter_excel(doc)
    chapter_settings(doc)
    chapter_generate(doc)
    chapter_examples(doc)
    chapter_language(doc)
    chapter_faq(doc)
    chapter_files(doc)

    OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(OUT))
    print("saved", OUT, OUT.stat().st_size)


if __name__ == "__main__":
    main()
