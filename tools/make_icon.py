# -*- coding: utf-8 -*-
"""拆机报告生成器图标：报告幻灯片 + 拆机徽标（螺丝刀）。"""
from PIL import Image, ImageDraw

S = 1024
BLUE_TOP, BLUE_BOT = (54, 124, 246), (22, 62, 172)
WHITE = (255, 255, 255)
ORANGE = (255, 140, 62)


def make(size=S):
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    u = size / 512.0
    def B(*v): return [x * u for x in v]
    def W(w): return max(1, int(w * u))

    grad = Image.new("RGB", (1, size))
    gd = ImageDraw.Draw(grad)
    for y in range(size):
        t = y / (size - 1)
        gd.point((0, y), tuple(int(BLUE_TOP[i] + (BLUE_BOT[i] - BLUE_TOP[i]) * t) for i in range(3)))
    grad = grad.resize((size, size))
    mask = Image.new("L", (size, size), 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, size - 1, size - 1], radius=int(size * 0.235), fill=255)
    img.paste(grad, (0, 0), mask)

    # 卡片
    d.rounded_rectangle(B(58, 66, 442, 398), radius=int(40 * u), fill=(9, 26, 70, 95))
    d.rounded_rectangle(B(50, 56, 434, 388), radius=int(40 * u), fill=WHITE)
    d.rounded_rectangle(B(50, 56, 434, 124), radius=int(40 * u), fill=(46, 113, 240))
    d.rectangle(B(50, 100, 434, 124), fill=(46, 113, 240))
    for cx in (90, 118, 146):
        d.ellipse(B(cx - 9, 82 - 9, cx + 9, 82 + 9), fill=WHITE)
    d.rounded_rectangle(B(86, 152, 268, 174), radius=int(11 * u), fill=(28, 39, 58))
    d.rounded_rectangle(B(86, 194, 398, 208), radius=int(7 * u), fill=(224, 231, 241))
    d.rounded_rectangle(B(86, 220, 318, 234), radius=int(7 * u), fill=(224, 231, 241))
    for x1, y1, x2, c in ((80, 320, 148, (152, 186, 247)),
                          (172, 286, 240, (88, 142, 240)),
                          (264, 250, 332, (32, 98, 226))):
        d.rounded_rectangle(B(x1, y1, x2, 366), radius=int(11 * u), fill=c)

    # 徽标
    cx, cy, r = 414, 400, 80
    d.ellipse(B(cx - r - 11, cy - r - 11, cx + r + 11, cy + r + 11), fill=WHITE)
    d.ellipse(B(cx - r, cy - r, cx + r, cy + r), fill=ORANGE)

    # 螺丝刀：手柄在左下，杆向右上，平口刀头
    d.line(B(376, 442, 412, 406), fill=WHITE, width=W(40))      # 手柄
    d.ellipse(B(376 - 20, 442 - 20, 376 + 20, 442 + 20), fill=WHITE)
    d.ellipse(B(412 - 20, 406 - 20, 412 + 20, 406 + 20), fill=WHITE)
    d.line(B(410, 408, 418, 400), fill=WHITE, width=W(24))      # 金属箍
    d.line(B(416, 400, 450, 366), fill=WHITE, width=W(12))      # 杆
    d.polygon(B(446, 358, 464, 366, 456, 374, 448, 372), fill=WHITE)  # 刀头
    for t in (0.22, 0.46, 0.70):
        x1 = 376 + (412 - 376) * t; y1 = 442 + (406 - 442) * t
        d.line([B(x1 - 17, y1 + 10), B(x1 + 7, y1 - 14)], fill=ORANGE, width=W(8))
    return img


if __name__ == "__main__":
    import sys
    from pathlib import Path
    out = Path(sys.argv[1] if len(sys.argv) > 1 else "assets")
    out.mkdir(parents=True, exist_ok=True)
    master = make(1024)
    master.resize((512, 512), Image.LANCZOS).save(out / "icon.png")
    master.save(out / "icon.ico", sizes=[(16,16),(24,24),(32,32),(48,48),(64,64),(128,128),(256,256)])
    for n in (48, 32, 16):
        master.resize((n, n), Image.LANCZOS).resize((256, 256), Image.NEAREST).save(out / ("preview%d.png" % n))
    print("ok")
