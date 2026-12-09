"""Clean up meal photos for the slides.

Usage: python3 clean_photos.py IN_DIR OUT_DIR [crops.json] [ratio, default 1 = square]

For every photo:
  - rotate it the right way up (phone orientation tag)
  - crop it to the ratio (square by default), either from a box given in crops.json (fractions of
    width/height: {"photo.jpg": [left, top, right, bottom]}) or around
    the centre; "pad" instead of a box extends the photo's plain edges
    to the ratio, so nothing is cut off
  - correct colour casts (partial white balance), lift dark photos,
    balance contrast and colour, and sharpen lightly
  - resize to 1600 px wide and save as a JPEG
"""
import json
import sys
from pathlib import Path

from PIL import Image, ImageEnhance, ImageFilter, ImageOps, ImageStat

RATIO = 1.0


def pad_ratio(im, edge=0.06):
    """Extend the photo to the ratio by stretching the thin strip of background
    along each edge (6% of the photo), so nothing in the middle is cut off."""
    w, h = im.size
    if w / h > RATIO:  # too wide: add strips above and below
        nh = round(w / RATIO); top = (nh - h) // 2; bot = nh - h - top; e = max(1, int(h * edge))
        out = Image.new("RGB", (w, nh))
        out.paste(im.crop((0, 0, w, e)).resize((w, top), Image.BICUBIC), (0, 0))
        out.paste(im, (0, top))
        out.paste(im.crop((0, h - e, w, h)).resize((w, bot), Image.BICUBIC), (0, top + h))
        out = _feather(out, [top, top + h], horizontal=True)
    else:  # too tall: add strips left and right
        nw = round(h * RATIO); left = (nw - w) // 2; right = nw - w - left; e = max(1, int(w * edge))
        out = Image.new("RGB", (nw, h))
        out.paste(im.crop((0, 0, e, h)).resize((left, h), Image.BICUBIC), (0, 0))
        out.paste(im, (left, 0))
        out.paste(im.crop((w - e, 0, w, h)).resize((right, h), Image.BICUBIC), (left + w, 0))
        out = _feather(out, [left, left + w], horizontal=False)
    return out


def _feather(im, seams, horizontal, band=40):
    """Hide the joins between the photo and the added strips with a soft blend."""
    soft = im.filter(ImageFilter.GaussianBlur(6))
    mask = Image.new("L", im.size, 0)
    px = mask.load(); w, h = im.size
    for s0 in seams:
        for d in range(-band, band + 1):
            v = int(255 * (1 - abs(d) / band))
            p = s0 + d
            if horizontal and 0 <= p < h:
                for x in range(w): px[x, p] = max(px[x, p], v)
            elif not horizontal and 0 <= p < w:
                for y in range(h): px[p, y] = max(px[p, y], v)
    return Image.composite(soft, im, mask)


def crop_ratio(im, box=None):
    if box == "pad":
        return pad_ratio(im)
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


def white_balance(im, strength=0.3):
    """Pull the average colour partway toward neutral grey (removes yellow/blue casts)."""
    r, g, b = ImageStat.Stat(im).mean
    grey = (r + g + b) / 3
    gains = [1 + strength * (grey / max(c, 1) - 1) for c in (r, g, b)]
    bands = [ch.point(lambda v, k=k: min(255, int(v * k))) for ch, k in zip(im.split(), gains)]
    return Image.merge("RGB", bands)


def clean(path, out, box=None):
    im = ImageOps.exif_transpose(Image.open(path)).convert("RGB")
    im = crop_ratio(im, box)
    im = white_balance(im)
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
