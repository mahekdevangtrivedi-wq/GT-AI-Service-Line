# -*- coding: utf-8 -*-
"""Abstract purple 'AI network' background for the proposal cover and section dividers -> assets/cover_bg.jpg (1920x1080)."""
import os, random, math
import numpy as np
from PIL import Image, ImageDraw, ImageFilter

W, H = 1920, 1080
random.seed(11); np.random.seed(11)
yy, xx = np.mgrid[0:H, 0:W].astype(np.float32)
t = np.clip((xx / W) * 0.55 + (yy / H) * 0.45, 0, 1)[..., None]
c0 = np.array([0x1E, 0x10, 0x3A], np.float32); c1 = np.array([0x4A, 0x2A, 0x7C], np.float32); c2 = np.array([0x7B, 0x3F, 0xA6], np.float32)
base = np.where(t < 0.55, c0 + (c1 - c0) * (t / 0.55), c1 + (c2 - c1) * ((t - 0.55) / 0.45))
img = Image.fromarray(np.clip(base, 0, 255).astype(np.uint8)).convert("RGBA")


def glow(cx, cy, r, col, a):
    g = Image.new("RGBA", (W, H), (0, 0, 0, 0)); d = ImageDraw.Draw(g)
    d.ellipse((cx - r, cy - r, cx + r, cy + r), fill=col + (a,))
    return g.filter(ImageFilter.GaussianBlur(r * 0.55))


for gl in (glow(1550, 330, 380, (0, 167, 181), 120), glow(1250, 900, 420, (150, 80, 210), 120), glow(250, 1000, 300, (232, 112, 95), 55), glow(1750, 920, 260, (242, 177, 60), 50)):
    img = Image.alpha_composite(img, gl)

ov = Image.new("RGBA", (W, H), (0, 0, 0, 0)); d = ImageDraw.Draw(ov)
for x in range(0, W, 36):                      # faint dot grid
    for y in range(0, H, 36): d.ellipse((x - 1, y - 1, x + 1, y + 1), fill=(255, 255, 255, 22))
cx, cy = 1450, 520
for r, a in ((260, 40), (420, 30), (600, 22), (800, 16)):   # concentric rings
    d.ellipse((cx - r, cy - r, cx + r, cy + r), outline=(255, 255, 255, a), width=2)
pts = []
while len(pts) < 120:
    x = np.random.normal(1400, 380); y = np.random.normal(540, 300)
    if 40 < x < W - 40 and 40 < y < H - 40 and all(math.hypot(x - px, y - py) > 70 for px, py in pts): pts.append((x, y))
for i, (x, y) in enumerate(pts):
    near = sorted(range(len(pts)), key=lambda j: math.hypot(x - pts[j][0], y - pts[j][1]))[1:4]
    for j in near:
        dist = math.hypot(x - pts[j][0], y - pts[j][1])
        if dist < 230: d.line((x, y, pts[j][0], pts[j][1]), fill=(255, 255, 255, int(90 - dist / 4)), width=2)
accent = [(0, 200, 215), (242, 177, 60), (232, 112, 95), (190, 150, 255)]
for i, (x, y) in enumerate(pts):
    big = i % 9 == 0
    col = accent[i % 4] if big else (255, 255, 255)
    r = 9 if big else 4
    d.ellipse((x - r * 2.6, y - r * 2.6, x + r * 2.6, y + r * 2.6), fill=col + (45,))
    d.ellipse((x - r, y - r, x + r, y + r), fill=col + (235,))
img = Image.alpha_composite(img, ov.filter(ImageFilter.GaussianBlur(0.6)))
vig = Image.new("RGBA", (W, H), (0, 0, 0, 0)); dv = ImageDraw.Draw(vig)    # left darkening for text legibility
for x in range(0, 900, 6): dv.rectangle((x, 0, x + 6, H), fill=(20, 8, 40, int(110 * (1 - x / 900))))
img = Image.alpha_composite(img, vig)
out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "cover_bg.jpg")
img.convert("RGB").save(out, quality=92); print(out)
