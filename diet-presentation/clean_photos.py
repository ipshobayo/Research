"""Clean up meal photos for the slides.

Usage: python3 clean_photos.py IN_DIR OUT_DIR [crops.json] [ratio, default 1 = square]

For every photo:
  - rotate it the right way up (phone orientation tag)
  - crop it to the ratio (square by default), either from a box given in crops.json (fractions of
    width/height: {"photo.jpg": [left, top, right, bottom]}) or around
    the centre
  - lift dark photos, balance contrast and colour, and sharpen lightly
  - resize to 1600 px wide and save as a JPEG
"""
import json
import sys
from pathlib import Path

from PIL import Image, ImageEnhance, ImageFilter, ImageOps, ImageStat

RATIO = 1.0


def crop_ratio(im, box=None):
    w, h = im.size
    if box:
        l, t, r, b = box
        im = im.crop((int(l * w), int(t * h), int(r * w), int(b * h)))
        w, h = im.size
    if w / h > RATIO:
        nw = int(h * RATIO)
        x = (w - nw) // 2
        return im.crop((x, 0, x + nw, h))
    nh = int(w / RATIO)
    y = (h - nh) // 2
    return im.crop((0, y, w, y + nh))


def clean(path, out, box=None):
    im = ImageOps.exif_transpose(Image.open(path)).convert("RGB")
    im = crop_ratio(im, box)
    lum = ImageStat.Stat(im.convert("L")).mean[0]
    if lum < 95:  # dark photo: brighten toward a normal exposure
        im = ImageEnhance.Brightness(im).enhance(min(1.8, 120 / max(lum, 1)))
    im = ImageOps.autocontrast(im, cutoff=1)
    im = ImageEnhance.Color(im).enhance(1.08)
    im = im.filter(ImageFilter.UnsharpMask(radius=2, percent=60, threshold=3))
    im = im.resize((1600, round(1600 / RATIO)), Image.LANCZOS)
    im.save(out, "JPEG", quality=88)


if __name__ == "__main__":
    src, dst = Path(sys.argv[1]), Path(sys.argv[2])
    crops = json.loads(Path(sys.argv[3]).read_text()) if len(sys.argv) > 3 else {}
    if len(sys.argv) > 4:
        RATIO = float(sys.argv[4])
    dst.mkdir(parents=True, exist_ok=True)
    for p in sorted(src.iterdir()):
        if p.suffix.lower() in {".jpg", ".jpeg", ".png", ".heic", ".webp"}:
            clean(p, dst / (p.stem + ".jpg"), crops.get(p.name))
            print("cleaned", p.name)
