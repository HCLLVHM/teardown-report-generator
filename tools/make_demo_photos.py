# -*- coding: utf-8 -*-
"""Generate synthetic teardown demo photos (no real devices or personal data)."""
from __future__ import annotations

import math
import random
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter, ImageFont

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "examples" / "demo-photos"
W, H = 1600, 1000

FONT = "C:/Windows/Fonts/segoeui.ttf"
FONT_B = "C:/Windows/Fonts/segoeuib.ttf"


def font(size, bold=False):
    try:
        return ImageFont.truetype(FONT_B if bold else FONT, size)
    except Exception:
        return ImageFont.load_default()


def bg(seed, tint=(20, 74, 70)):
    random.seed(seed)
    im = Image.new("RGB", (W, H))
    px = im.load()
    for y in range(H):
        for x in range(0, W - 1, 2):
            v = 0.55 + 0.35 * (1 - y / H) + 0.10 * (1 - x / W)
            c = (int(tint[0] * v + 55), int(tint[1] * v + 80), int(tint[2] * v + 78))
            px[x, y] = c
            px[x + 1, y] = c
    # soft light bloom
    light = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    ld = ImageDraw.Draw(light)
    ld.ellipse((-200, -300, 900, 700), fill=(255, 255, 255, 35))
    light = light.filter(ImageFilter.GaussianBlur(160))
    im = Image.alpha_composite(im.convert("RGBA"), light).convert("RGB")
    return im


def shadow(im, draw_fn, blur=26, alpha=110):
    lay = Image.new("RGBA", im.size, (0, 0, 0, 0))
    draw_fn(ImageDraw.Draw(lay), (0, 0, 0, alpha))
    lay = lay.filter(ImageFilter.GaussianBlur(blur))
    return Image.alpha_composite(im.convert("RGBA"), lay)


def grain(im, seed, amount=7):
    random.seed(seed)
    noise = Image.effect_noise(im.size, 22).convert("L")
    noise = noise.point(lambda v: int((v - 128) * amount / 32))
    return Image.blend(im, Image.composite(im, noise.convert("RGB"), Image.new("L", im.size, 128)), 0.04)


def finish(im, seed, sn, idx):
    random.seed(seed)
    px = im.load()
    for _ in range(9000):
        x = random.randrange(W); y = random.randrange(H)
        r, g, b = px[x, y]
        d = random.randint(-8, 8)
        px[x, y] = (max(0, min(255, r + d)), max(0, min(255, g + d)), max(0, min(255, b + d)))
    # subtle vignette
    vig = Image.new("L", (W, H), 0)
    vd = ImageDraw.Draw(vig)
    vd.ellipse((-300, -250, W + 300, H + 250), fill=255)
    vig = vig.filter(ImageFilter.GaussianBlur(180))
    dark = Image.new("RGB", (W, H), (3, 12, 14))
    im = Image.composite(im, dark, vig)
    d = ImageDraw.Draw(im, "RGBA")
    d.text((W - 26, H - 34), "DEMO | synthetic illustration", font=font(20), fill=(255, 255, 255, 120), anchor="rs")
    d.text((28, 26), "DEMO  " + sn + "  |  " + str(idx).zfill(2), font=font(22, True), fill=(255, 255, 255, 150))
    return im


def screw(d, cx, cy, r=12, col=(196, 201, 207)):
    d.ellipse((cx - r, cy - r, cx + r, cy + r), fill=col, outline=(90, 96, 104), width=3)
    d.line((cx - r * 0.5, cy - r * 0.5, cx + r * 0.5, cy + r * 0.5), fill=(70, 76, 84), width=4)
    d.line((cx - r * 0.5, cy + r * 0.5, cx + r * 0.5, cy - r * 0.5), fill=(70, 76, 84), width=4)


def label(d, cx, cy, lines, fs=28, fg=(34, 38, 44)):
    f = font(fs, True)
    lh = fs + 10
    y = cy - lh * len(lines) / 2
    for s in lines:
        d.text((cx, y), s, font=f, fill=fg, anchor="mt")
        y += lh


def speaker_overview(sn, accent):
    im = bg(11)
    def sh(d, c):
        d.ellipse((470, 520, 1180, 900), fill=c)
    im = shadow(im, sh)
    d = ImageDraw.Draw(im)
    # body shadow base
    d.rounded_rectangle((560, 360, 1040, 700), radius=140, fill=(218, 222, 226), outline=(150, 156, 162), width=5)
    # fabric top
    d.ellipse((535, 270, 1065, 600), fill=(42, 45, 52), outline=(26, 28, 33), width=8)
    # mesh dots
    for iy in range(18):
        for ix in range(30):
            ang = (ix / 30.0) * math.tau
            rr = (iy / 18.0) ** 0.5 * 0.46
            x = 800 + math.cos(ang) * 255 * rr
            y = 435 + math.sin(ang) * 155 * rr
            if ((x - 800) / 255) ** 2 + ((y - 435) / 155) ** 2 < 0.93:
                d.ellipse((x - 2.2, y - 2.2, x + 2.2, y + 2.2), fill=(88, 93, 104))
    # top ring highlight
    d.arc((548, 283, 1052, 587), 195, 330, fill=(110, 116, 128), width=8)
    # buttons
    for bx in (680, 760, 840, 920):
        d.ellipse((bx - 14, 492, bx + 14, 520), fill=(70, 74, 82), outline=(112, 118, 126), width=2)
    d.ellipse((778, 486, 822, 530), fill=accent)
    # front led
    d.rounded_rectangle((760, 642, 840, 650), radius=4, fill=accent)
    # brand plate
    d.rounded_rectangle((690, 690, 910, 748), radius=12, fill=(240, 242, 244))
    d.text((800, 718), "DEMO SPEAKER", font=font(22, True), fill=(58, 64, 72), anchor="mm")
    return im


def bottom_cover(sn, pn):
    im = bg(12)
    def sh(d, c):
        d.ellipse((470, 310, 1140, 840), fill=c)
    im = shadow(im, sh)
    d = ImageDraw.Draw(im)
    d.ellipse((480, 190, 1120, 760), fill=(225, 228, 232), outline=(160, 166, 172), width=6)
    d.ellipse((530, 240, 1070, 710), fill=(238, 240, 243), outline=(188, 193, 199), width=4)
    d.ellipse((690, 390, 910, 590), fill=(214, 218, 222), outline=(176, 181, 187), width=3)
    for a in range(6):
        ang = a * math.tau / 6 + 0.35
        sx = 800 + math.cos(ang) * 285
        sy = 475 + math.sin(ang) * 215
        screw(d, sx, sy, 14)
    d.rounded_rectangle((620, 600, 980, 704), radius=8, fill=(250, 251, 252), outline=(150, 156, 162), width=2)
    d.text((800, 624), "MODEL  Demo Speaker", font=font(22, True), fill=(30, 34, 40), anchor="mt")
    d.text((800, 658), "SN  " + sn + "   P/N  " + pn, font=font(20), fill=(42, 48, 56), anchor="mt")
    d.text((800, 684), "DEMO UNIT - NOT FOR RESALE", font=font(16), fill=(120, 126, 134), anchor="mt")
    d.arc((500, 205, 1100, 745), 190, 300, fill=(255, 255, 255), width=10)
    return im


def top_frame(accent):
    im = bg(13)
    def sh(d, c):
        d.rounded_rectangle((470, 300, 1140, 720), radius=60, fill=c)
    im = shadow(im, sh)
    d = ImageDraw.Draw(im)
    d.rounded_rectangle((430, 210, 1170, 760), radius=70, fill=(236, 238, 241), outline=(158, 164, 171), width=7)
    d.rounded_rectangle((520, 290, 1080, 680), radius=50, fill=(52, 56, 63), outline=(30, 33, 38), width=6)
    # inner cavity
    d.rounded_rectangle((570, 335, 1030, 635), radius=34, fill=(30, 33, 38))
    # foam strips
    for x in (600, 940):
        d.rounded_rectangle((x, 360, x + 36, 610), radius=10, fill=(96, 100, 108))
    # ribs
    for y in range(380, 620, 42):
        d.rounded_rectangle((690, y, 910, y + 14), radius=5, fill=(48, 52, 60))
    # screw bosses
    for cx, cy in ((470, 250), (1130, 250), (470, 720), (1130, 720)):
        d.ellipse((cx - 28, cy - 28, cx + 28, cy + 28), fill=(214, 218, 223), outline=(140, 146, 153), width=3)
        screw(d, cx, cy, 10)
    d.rounded_rectangle((730, 690, 870, 726), radius=6, fill=accent)
    d.text((800, 708), "DEMO", font=font(19, True), fill=(255, 255, 255), anchor="mm")
    return im


def housing_open(accent):
    im = bg(14)
    def sh(d, c):
        d.rounded_rectangle((420, 250, 1180, 790), radius=80, fill=c)
    im = shadow(im, sh)
    d = ImageDraw.Draw(im)
    d.rounded_rectangle((380, 170, 1220, 800), radius=80, fill=(218, 222, 227), outline=(140, 146, 153), width=8)
    d.rounded_rectangle((470, 260, 1130, 720), radius=56, fill=(54, 58, 65), outline=(30, 34, 40), width=6)
    # ribs & walls
    d.rounded_rectangle((520, 310, 1080, 670), radius=40, fill=(43, 46, 53))
    for x in (580, 720, 860, 1000):
        d.rounded_rectangle((x, 330, x + 22, 650), radius=10, fill=(78, 83, 92))
    # mounting posts
    for cx, cy in ((505, 285), (1095, 285), (505, 695), (1095, 695), (800, 670)):
        d.ellipse((cx - 24, cy - 24, cx + 24, cy + 24), fill=(110, 115, 124), outline=(25, 28, 33), width=3)
        d.ellipse((cx - 10, cy - 10, cx + 10, cy + 10), fill=(28, 31, 37))
    # cable channel
    d.line((610, 560, 990, 560), fill=accent, width=8)
    d.text((800, 530), "DEMO HOUSING", font=font(22, True), fill=(170, 176, 186), anchor="mm")
    return im


def pcb(sn, top=True, accent=(46, 120, 98)):
    im = bg(15 if top else 16)
    def sh(d, c):
        d.rounded_rectangle((450, 190, 1170, 810), radius=40, fill=c)
    im = shadow(im, sh)
    d = ImageDraw.Draw(im)
    board = (24, 86, 64) if top else (18, 74, 56)
    d.rounded_rectangle((370, 100, 1230, 880), radius=44, fill=board, outline=(12, 48, 38), width=8)
    # traces
    random.seed(99 if top else 77)
    for _ in range(80):
        x1 = random.randint(410, 1180); y1 = random.randint(150, 830)
        x2 = x1 + random.randint(-240, 240); y2 = y1 + random.randint(-160, 160)
        d.line((x1, y1, x2, y2), fill=(52, 132, 96), width=3)
        d.ellipse((x1 - 5, y1 - 5, x1 + 5, y1 + 5), fill=(150, 188, 92))
    # mounting holes
    for cx, cy in ((410, 145), (1190, 145), (410, 835), (1190, 835)):
        d.ellipse((cx - 26, cy - 26, cx + 26, cy + 26), fill=(190, 194, 198), outline=(30, 60, 50), width=4)
        d.ellipse((cx - 12, cy - 12, cx + 12, cy + 12), fill=(8, 26, 22))
    if top:
        # chips
        chips = [((590, 290, 820, 520), "DEMO-SOC-100", (40, 44, 50)),
                 ((900, 250, 1080, 410), "DEMO-WIFI-6", (52, 56, 64)),
                 ((900, 540, 1080, 690), "DEMO-MEM-256", (44, 48, 56)),
                 ((600, 620, 750, 760), "DEMO-AUDIO", (36, 40, 46))]
        for (x1, y1, x2, y2), txt, col in chips:
            d.rounded_rectangle((x1, y1, x2, y2), radius=10, fill=col, outline=(14, 16, 20), width=4)
            d.text(((x1 + x2) / 2, (y1 + y2) / 2), txt, font=font(19, True), fill=(190, 196, 204), anchor="mm")
        # connector
        d.rounded_rectangle((820, 680, 950, 780), radius=8, fill=(228, 230, 232), outline=(90, 96, 104), width=4)
        d.text((885, 730), "J1 FPC", font=font(17, True), fill=(40, 44, 50), anchor="mm")
        d.rounded_rectangle((470, 530, 560, 700), radius=10, fill=(210, 214, 218), outline=(100, 106, 114), width=3)
        d.text((515, 615), "BT1", font=font(18, True), fill=(40, 44, 50), anchor="mm")
    else:
        # solder pads
        for iy in range(7):
            for ix in range(10):
                x = 470 + ix * 64; y = 200 + iy * 78
                d.rounded_rectangle((x, y, x + 40, y + 36), radius=5, fill=(196, 201, 207), outline=(92, 98, 104), width=2)
        d.rounded_rectangle((650, 420, 950, 640), radius=16, fill=(90, 95, 102), outline=(40, 44, 50), width=4)
        d.text((800, 530), "DEMO PCB BOTTOM", font=font(24, True), fill=(210, 214, 220), anchor="mm")
    d.text((420, 850), "DEMO-2026  " + sn, font=font(20, True), fill=(190, 208, 198), anchor="lm")
    return im


def battery(sn):
    im = bg(17)
    def sh(d, c):
        d.rounded_rectangle((430, 320, 1170, 720), radius=50, fill=c)
    im = shadow(im, sh)
    d = ImageDraw.Draw(im)
    d.rounded_rectangle((400, 260, 1160, 740), radius=46, fill=(178, 184, 192), outline=(112, 118, 126), width=7)
    d.rounded_rectangle((430, 290, 1130, 710), radius=36, fill=(206, 211, 217), outline=(150, 156, 164), width=4)
    # battery label
    d.rounded_rectangle((510, 340, 1050, 640), radius=14, fill=(238, 240, 243), outline=(150, 156, 164), width=2)
    d.rectangle((510, 340, 1050, 400), fill=(44, 64, 110))
    d.text((780, 370), "Li-ion Polymer Battery 5000mAh", font=font(24, True), fill=(255, 255, 255), anchor="mm")
    label(d, 780, 480, ["MODEL  DEMO-BAT-50", "SN  " + sn, "3.85V  19.25Wh  DEMO"], fs=25)
    d.text((780, 600), "Synthetic demo component", font=font(20), fill=(110, 116, 124), anchor="mm")
    # tabs + wires
    d.rounded_rectangle((1000, 270, 1100, 310), radius=6, fill=(196, 162, 86))
    d.rounded_rectangle((1130, 260, 1200, 330), radius=10, fill=(32, 34, 38))
    d.line((1100, 288, 1130, 290), fill=(220, 60, 50), width=8)
    d.line((1125, 300, 1160, 310), fill=(40, 40, 44), width=8)
    return im


def layout(sn, accent):
    im = bg(18)
    d = ImageDraw.Draw(im)
    # table layout: 6 parts
    def part_box(x, y, w, h, col, title):
        d.rounded_rectangle((x, y, x + w, y + h), radius=22, fill=(220, 224, 228), outline=(146, 152, 160), width=4)
        d.text((x + w / 2, y + h - 26), title, font=font(20, True), fill=(40, 46, 54), anchor="mm")
    part_box(140, 170, 420, 280, None, "Top housing")
    d.ellipse((250, 210, 450, 360), fill=(48, 51, 59))
    part_box(620, 170, 420, 280, None, "Speaker driver")
    d.ellipse((730, 205, 930, 365), fill=(110, 114, 122), outline=(40, 44, 50), width=6)
    d.ellipse((775, 245, 885, 325), fill=(60, 64, 72))
    part_box(1100, 170, 360, 280, None, "PCB")
    d.rounded_rectangle((1150, 220, 1410, 370), radius=12, fill=(24, 86, 64))
    d.rectangle((1220, 255, 1320, 330), fill=(40, 44, 50))
    part_box(140, 560, 420, 280, None, "Battery")
    d.rounded_rectangle((220, 610, 480, 770), radius=18, fill=(190, 196, 202), outline=(120, 126, 134), width=4)
    part_box(620, 560, 420, 280, None, "Main board")
    d.rounded_rectangle((690, 610, 960, 770), radius=12, fill=(28, 96, 72))
    part_box(1100, 560, 360, 280, None, "Screws")
    for i in range(6):
        screw(d, 1160 + (i % 3) * 120, 660 + (i // 3) * 100, 22)
    # callout badge
    d.rounded_rectangle((620, 40, 980, 116), radius=20, fill=(24, 30, 40))
    d.text((800, 78), "DEMO  " + sn, font=font(30, True), fill=(255, 255, 255), anchor="mm")
    return im


def make_set(folder, sn, pn, idx0, accent):
    folder.mkdir(parents=True, exist_ok=True)
    makers = [
        lambda: speaker_overview(sn, accent),
        lambda: bottom_cover(sn, pn),
        lambda: top_frame(accent),
        lambda: housing_open(accent),
        lambda: pcb(sn, True),
        lambda: pcb(sn, False),
        lambda: battery(sn),
        lambda: layout(sn, accent),
    ]
    for i, fn in enumerate(makers, 1):
        im = fn().convert("RGB")
        im = finish(im, idx0 + i, sn, i)
        im.save(folder / ("IMG_%04d.jpg" % i), "JPEG", quality=90, optimize=True)


def main():
    accents = [
        ("DEMO-2026-0001", "PN-DEMO-001", (54, 150, 220)),
        ("DEMO-2026-0002", "PN-DEMO-002", (66, 176, 120)),
        ("DEMO-2026-0003", "PN-DEMO-003", (230, 152, 70)),
    ]
    base = OUT / "Demo Speaker" / "DEMO"
    for k, (sn, pn, accent) in enumerate(accents):
        make_set(base / sn, sn, pn, 100 + k * 10, accent)
    print("generated", sum(1 for _ in (OUT).rglob("*.jpg")), "images in", OUT)


if __name__ == "__main__":
    main()
