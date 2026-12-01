"""Ghép ảnh slide_XX.png thành ảnh tổng quan (lưới) để rà soát nhanh.

    python scripts/khbd/contact_sheet.py <thư mục ảnh> <ảnh ra> [--cols 4] [--width 480] [--from 1] [--to 99]
"""
import argparse, glob, os
from PIL import Image, ImageDraw

ap = argparse.ArgumentParser()
ap.add_argument("dir"); ap.add_argument("out")
ap.add_argument("--cols", type=int, default=4); ap.add_argument("--width", type=int, default=480)
ap.add_argument("--from", dest="a", type=int, default=1); ap.add_argument("--to", dest="b", type=int, default=99)
a = ap.parse_args()
files = sorted(glob.glob(os.path.join(a.dir, "slide_*.png")))[a.a - 1:a.b]
ims = [Image.open(f).convert("RGB") for f in files]
w = a.width; h = int(w * ims[0].height / ims[0].width)
rows = (len(ims) + a.cols - 1) // a.cols
sheet = Image.new("RGB", (a.cols * (w + 8) + 8, rows * (h + 26) + 8), "white")
d = ImageDraw.Draw(sheet)
for i, im in enumerate(ims):
    x = 8 + (i % a.cols) * (w + 8); y = 8 + (i // a.cols) * (h + 26)
    sheet.paste(im.resize((w, h)), (x, y + 18))
    d.text((x, y + 2), os.path.basename(files[i]), fill="black")
sheet.save(a.out)
