"""Renders a terminal session (text) to a PNG for the docs."""
import sys, textwrap
from PIL import Image, ImageDraw, ImageFont

src, dst = sys.argv[1], sys.argv[2]
font = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf", 26)
lines = []
for raw in open(src).read().rstrip("\n").splitlines():
    lines += textwrap.wrap(raw, 104, subsequent_indent=" " * 15, drop_whitespace=False) or [""]
w, lh, pad = 104 * 16 + 80, 34, 40
img = Image.new("RGB", (w, pad * 2 + lh * len(lines) + 30), "#1e1e1e")
d = ImageDraw.Draw(img)
for i, l in enumerate(lines):
    col = "#d4d4d4"
    s = l.strip()
    if s.startswith("Scan serial"): col = "#4fc1ff"
    elif s.startswith(("ERROR CODE", "REWORK CARD", "DEBUG STEPS")): col = "#ffd866"
    elif s.startswith(">>") or s.startswith("!!"): col = "#ff8c8c"
    elif s.startswith(("Location", "Remove", "Install")): col = "#a9dc76"
    d.text((pad, pad + 20 + i * lh), l, font=font, fill=col)
img.save(dst)
