"""Draw the Citeranto icon (an original design): two pages and an arrow that carries a citation mark
from one to the other.

    python tools/launcher/make_icon.py          writes citeranto.ico (16-256 px) next to this script
    python tools/launcher/make_icon.py FOLDER   writes FOLDER/citeranto.ico and FOLDER/icon.png (256 px preview)

The icon is used only inside citeranto.exe, the file that starts the window on Windows (see build.py).

Needs: pip install cairocffi pillow"""
import io
import math
import os
import sys
import cairocffi as cairo
from PIL import Image

def draw(size):
    s = cairo.ImageSurface(cairo.FORMAT_ARGB32, size, size)
    c = cairo.Context(s)
    c.scale(size / 256.0, size / 256.0)

    def rrect(x, y, w, h, r):
        c.new_sub_path()
        c.arc(x + w - r, y + r, r, -math.pi / 2, 0)
        c.arc(x + w - r, y + h - r, r, 0, math.pi / 2)
        c.arc(x + r, y + h - r, r, math.pi / 2, math.pi)
        c.arc(x + r, y + r, r, math.pi, 3 * math.pi / 2)
        c.close_path()

    # background
    rrect(8, 8, 240, 240, 52)
    g = cairo.LinearGradient(0, 8, 0, 248)
    g.add_color_stop_rgb(0, 0.16, 0.42, 0.66)
    g.add_color_stop_rgb(1, 0.09, 0.27, 0.47)
    c.set_source(g)
    c.fill()

    # back page (left) and front page (right)
    for x, y, shade in ((40, 58, 0.80), (110, 96, 1.0)):
        rrect(x, y, 106, 128, 14)
        c.set_source_rgb(shade, shade, shade)
        c.fill()
    # text lines on the front page
    c.set_source_rgb(0.62, 0.70, 0.78)
    for i, w in enumerate((70, 70, 52)):
        rrect(128, 150 + i * 20, w, 9, 4.5)
        c.fill()
    # citation mark on the back page: two dots with tails (a closing quotation mark)
    c.set_source_rgb(0.09, 0.27, 0.47)
    for dx in (0, 28):
        c.arc(66 + dx, 92, 11, 0, 2 * math.pi)
        c.fill()
        c.move_to(66 + dx + 11, 92)
        c.curve_to(66 + dx + 12, 108, 66 + dx + 2, 118, 66 + dx - 8, 121)
        c.line_to(66 + dx - 8, 114)
        c.curve_to(66 + dx - 2, 110, 66 + dx + 2, 104, 66 + dx, 103)
        c.close_path()
        c.fill()
    # the same mark on the front page, where the arrow lands
    c.set_source_rgb(0.95, 0.55, 0.13)
    for dx in (0, 28):
        c.arc(140 + dx, 124, 9, 0, 2 * math.pi)
        c.fill()
        c.move_to(140 + dx + 9, 124)
        c.curve_to(140 + dx + 10, 137, 140 + dx + 2, 145, 140 + dx - 7, 147)
        c.line_to(140 + dx - 7, 141)
        c.curve_to(140 + dx - 2, 138, 140 + dx + 1, 133, 140 + dx, 132)
        c.close_path()
        c.fill()
    # curved arrow from the back page over to the front page
    c.set_line_width(16)
    c.set_line_cap(cairo.LINE_CAP_ROUND)
    c.set_source_rgb(0.95, 0.55, 0.13)
    c.move_to(118, 46)
    c.curve_to(162, 28, 202, 44, 206, 74)
    c.stroke()
    c.move_to(222, 66)
    c.line_to(206, 98)
    c.line_to(186, 70)
    c.close_path()
    c.fill()
    buf = io.BytesIO()
    s.write_to_png(buf)
    return Image.open(io.BytesIO(buf.getvalue())).convert('RGBA')

out = sys.argv[1] if len(sys.argv) > 1 else os.path.dirname(os.path.abspath(__file__))
if len(sys.argv) > 1:
    draw(256).save(os.path.join(out, 'icon.png'))
sizes = [16, 24, 32, 48, 64, 128, 256]
imgs = [draw(n) for n in sizes]
imgs[-1].save(os.path.join(out, 'citeranto.ico'), sizes=[(n, n) for n in sizes], append_images=imgs[:-1])
