# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later
"""Draw the bright pink toolbar icons (needs Pillow). The PNGs are committed."""
import os

from PIL import Image, ImageDraw

PINK = (255, 20, 147, 255)
CLEAR = (0, 0, 0, 0)
HERE = os.path.dirname(os.path.abspath(__file__))


def draw(name, size):
    scale = 8  # draw large, then shrink for smooth edges
    image = Image.new("RGBA", (64 * scale, 64 * scale), CLEAR)
    pen = ImageDraw.Draw(image)

    def line(*points, width=6):
        pen.line([v * scale for v in points], fill=PINK, width=width * scale, joint="curve")

    def box(x0, y0, x1, y1, fill=None, width=5, radius=3):
        pen.rounded_rectangle([x0 * scale, y0 * scale, x1 * scale, y1 * scale], radius * scale,
                              fill=fill, outline=PINK, width=width * scale)

    def shape(*points):
        pen.polygon([v * scale for v in points], fill=PINK)

    if name == "convert":  # a large letter A with an up arrow
        line(4, 56, 21, 10, 38, 56, width=8)
        line(11, 40, 31, 40, width=7)
        line(52, 56, 52, 22, width=8)
        shape(40, 26, 52, 6, 64, 26)
    elif name == "cleanup":  # broom
        line(56, 6, 32, 32, width=7)
        shape(22, 24, 42, 44, 24, 62, 4, 42)
        for x in (12, 20, 28):
            line(x, x + 24, x + 9, x + 15, width=2)
    elif name == "styles":  # paragraph mark
        pen.ellipse([8 * scale, 6 * scale, 36 * scale, 34 * scale], fill=PINK)
        line(28, 9, 56, 9)
        line(31, 9, 31, 58)
        line(46, 9, 46, 58)
    elif name == "page":  # page with a picture
        box(10, 4, 54, 60)
        shape(16, 50, 28, 32, 36, 43, 41, 37, 48, 50)
        pen.ellipse([34 * scale, 13 * scale, 46 * scale, 25 * scale], fill=PINK)
    elif name == "contents":  # contents lines with page numbers
        for y in (12, 27, 42, 57):
            line(5, y, 36, y)
            box(48, y - 5, 60, y + 5, fill=PINK, width=1, radius=2)
    elif name == "tables":  # grid with a filled header row
        box(5, 9, 59, 55)
        box(5, 9, 59, 23, fill=PINK)
        line(5, 39, 59, 39, width=4)
        line(23, 23, 23, 55, width=4)
        line(41, 23, 41, 55, width=4)
    elif name == "tools":  # wrench
        line(12, 54, 38, 28, width=12)
        pen.ellipse([28 * scale, 4 * scale, 62 * scale, 38 * scale], fill=PINK)
        pen.polygon([v * scale for v in (45, 21, 55, 0, 68, 11)], fill=CLEAR)
        pen.ellipse([5 * scale, 47 * scale, 19 * scale, 61 * scale], fill=PINK)
    else:
        raise ValueError(name)
    return image.resize((size, size), Image.LANCZOS)


def main():
    for name in ("convert", "cleanup", "styles", "page", "contents", "tables", "tools"):
        for size in (16, 26):
            draw(name, size).save(os.path.join(HERE, "icons", "%s_%d.png" % (name, size)))


if __name__ == "__main__":
    main()
