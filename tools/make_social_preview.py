# -*- coding: utf-8 -*-
"""Generate assets/social-preview.png (1280x640) from project screenshots."""
from __future__ import annotations

from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter, ImageFont

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "assets" / "social-preview.png"
W, H = 1280, 640


def find_font(candidates: list[str], size: int) -> ImageFont.FreeTypeFont:
    for candidate in candidates:
        if Path(candidate).is_file():
            return ImageFont.truetype(candidate, size)
    return ImageFont.load_default()


def zh_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    win = "C:/Windows/Fonts/msyhbd.ttc" if bold else "C:/Windows/Fonts/msyh.ttc"
    linux = "/usr/share/fonts/opentype/noto/NotoSansCJK-%s.ttc" % ("Bold" if bold else "Regular")
    return find_font([win, "/System/Library/Fonts/PingFang.ttc", linux], size)


def en_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    win = "C:/Windows/Fonts/segoeuib.ttf" if bold else "C:/Windows/Fonts/segoeui.ttf"
    return find_font([win, "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold
                      else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"], size)


def fit_font(draw: ImageDraw.ImageDraw, text: str, maker, size: int, max_w: int):
    while size > 12:
        font = maker(size)
        if draw.textlength(text, font=font) <= max_w:
            return font
        size -= 2
    return maker(size)


def rounded_card(base: Image.Image, src_path: Path, xy: tuple[int, int], wh: tuple[int, int],
                 radius: int = 16, border: int = 6, shadow: int = 26) -> None:
    x, y = xy
    w, h = wh
    img = Image.open(src_path).convert("RGB").resize((w, h), Image.LANCZOS)
    mask = Image.new("L", (w, h), 0)
    ImageDraw.Draw(mask).rounded_rectangle((0, 0, w - 1, h - 1), radius=radius, fill=255)
    if shadow:
        sh = Image.new("L", base.size, 0)
        ImageDraw.Draw(sh).rounded_rectangle((x + 4, y + 14, x + w + 4, y + h + 14),
                                             radius=radius, fill=150)
        sh = sh.filter(ImageFilter.GaussianBlur(shadow))
        dark = Image.new("RGBA", base.size, (0, 0, 0, 255))
        base.paste(dark, (0, 0), sh)
    base.paste(img, (x, y), mask)
    if border:
        bd = ImageDraw.Draw(base)
        bd.rounded_rectangle((x, y, x + w - 1, y + h - 1), radius=radius,
                             outline=(226, 232, 240, 230), width=border)


def main() -> int:
    base = Image.new("RGBA", (W, H), (9, 15, 28, 255))
    grad = Image.new("RGBA", (W, H), (9, 15, 28, 255))
    gd = ImageDraw.Draw(grad)
    for row in range(H):
        t = row / (H - 1)
        gd.line([(0, row), (W, row)],
                fill=(int(9 + 4 * t), int(15 + 8 * t), int(28 + 18 * t), 255))
    base = Image.alpha_composite(base, grad)

    glow = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    ImageDraw.Draw(glow).ellipse((760, -270, 1500, 420), fill=(14, 165, 160, 95))
    glow = glow.filter(ImageFilter.GaussianBlur(130))
    base = Image.alpha_composite(base, glow)

    grid = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    gd = ImageDraw.Draw(grid)
    for gx in range(0, W, 64):
        gd.line([(gx, 0), (gx, H)], fill=(148, 163, 184, 12), width=1)
    for gy in range(0, H, 64):
        gd.line([(0, gy), (W, gy)], fill=(148, 163, 184, 12), width=1)
    base = Image.alpha_composite(base, grid)

    # Right side: report preview card behind, app window screenshot in front.
    rounded_card(base, ROOT / "docs" / "report" / "效果-照片页.png", (704, 86), (500, 281),
                 radius=14, border=6)
    rounded_card(base, ROOT / "docs" / "shots" / "ui-main-zh.png", (664, 268), (306, 306),
                 radius=18, border=6, shadow=22)

    d = ImageDraw.Draw(base, "RGBA")
    icon_path = ROOT / "assets" / "icon.png"
    if icon_path.is_file():
        icon = Image.open(icon_path).convert("RGBA").resize((50, 50), Image.LANCZOS)
        base.paste(icon, (72, 74), icon)
    d = ImageDraw.Draw(base, "RGBA")
    d.text((134, 86), "HCLStudio  ·  Open Source", font=en_font(23, True), fill=(125, 211, 252, 255))

    title = "拆机报告生成器"
    title_font = fit_font(d, title, lambda s: zh_font(s, True), 82, 590)
    d.text((72, 138), title, font=title_font, fill=(248, 250, 252, 255))
    d.text((74, 250), "Teardown Report Generator", font=en_font(36, True), fill=(226, 232, 240, 255))

    d.rounded_rectangle((72, 316, 162, 321), radius=2, fill=(45, 212, 191, 255))
    d.text((72, 342), "把照片文件夹和 Excel 记录表，自动排版成", font=zh_font(25), fill=(203, 213, 225, 255))
    d.text((72, 382), "标准化的 PPTX 拆机报告。", font=zh_font(25), fill=(203, 213, 225, 255))

    chips = ["完全离线", "中 / EN / VI", "批量生成", "MIT 开源"]
    cx, cy = 72, 448
    chip_font = zh_font(19)
    for chip in chips:
        tw = int(d.textlength(chip, font=chip_font))
        cw = tw + 30
        d.rounded_rectangle((cx, cy, cx + cw, cy + 42), radius=21,
                            fill=(255, 255, 255, 18), outline=(125, 211, 252, 95), width=2)
        d.text((cx + 15, cy + 7), chip, font=chip_font, fill=(226, 232, 240, 255))
        cx += cw + 10

    d.line([(72, 552), (604, 552)], fill=(148, 163, 184, 55), width=1)
    d.text((72, 570), "github.com/HCLLVHM/teardown-report-generator",
           font=find_font(["C:/Windows/Fonts/consola.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf"], 18),
           fill=(148, 163, 184, 255))

    # Synthetic data note near the stack.
    note = "Demo data · 合成示例"
    nf = zh_font(15)
    nw = int(d.textlength(note, font=nf))
    d.rounded_rectangle((1188 - nw - 24, 574, 1204, 606), radius=16,
                        fill=(15, 23, 42, 195), outline=(148, 163, 184, 85), width=1)
    d.text((1188 - nw - 12, 580), note, font=nf, fill=(203, 213, 225, 235))

    OUT.parent.mkdir(parents=True, exist_ok=True)
    base.convert("RGB").save(OUT, optimize=True)
    print("saved", OUT, Image.open(OUT).size, OUT.stat().st_size, "B")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
