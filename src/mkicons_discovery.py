# -*- coding: utf-8 -*-
"""White line icons for the discovery-session deck: clock, repeat, layers, target. Written to src/assets (159x159)."""
import os
from PIL import Image, ImageDraw

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
S = 4; N = 159 * S; W = 7 * S


def canvas():
    im = Image.new("RGBA", (N, N), (0, 0, 0, 0)); return im, ImageDraw.Draw(im)


def done(im, name): im.resize((159, 159), Image.LANCZOS).save(os.path.join(OUT, name + ".png"))


def p(x, y): return (x * S, y * S)


im, d = canvas()   # clock
d.ellipse([p(26, 26), p(133, 133)], outline="white", width=W)
d.line([p(79.5, 48), p(79.5, 82), p(104, 96)], fill="white", width=W, joint="curve")
done(im, "ic_clock")

im, d = canvas()   # repeat (two arrows chasing each other)
d.arc([p(30, 30), p(129, 129)], 200, 340, fill="white", width=W)
d.arc([p(30, 30), p(129, 129)], 20, 160, fill="white", width=W)
d.polygon([p(118, 40), p(132, 62), p(106, 62)], fill="white")
d.polygon([p(41, 119), p(27, 97), p(53, 97)], fill="white")
done(im, "ic_repeat")

im, d = canvas()   # layers (resources)
for k, y in enumerate((52, 76, 100)):
    pts = [p(79.5, y - 26), p(130, y), p(79.5, y + 26), p(29, y)]
    d.line(pts + [pts[0]], fill="white", width=W - 8, joint="curve")
done(im, "ic_layers")

im, d = canvas()   # target
for r in (52, 34, 16):
    d.ellipse([p(79.5 - r, 79.5 - r), p(79.5 + r, 79.5 + r)], outline="white", width=W - 1)
d.ellipse([p(73, 73), p(86, 86)], fill="white")
done(im, "ic_target")
print("icons written")
