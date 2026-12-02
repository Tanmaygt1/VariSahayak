"""Turns raw phone screenshots in _tmp/shots into framed phone mockups in _tmp/phones.

Crops the status bar (it shows the owner's notification icons), blurs anything that
identifies a real person, and draws a simple dark bezel with rounded corners.
"""
import os
from PIL import Image, ImageDraw, ImageFilter

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(HERE, "_tmp", "shots")
OUT = os.path.join(HERE, "_tmp", "phones")
os.makedirs(OUT, exist_ok=True)

TOP, BOTTOM = 128, 2745          # drop status bar and the gesture handle
BLUR = {                          # (x0, y0, x1, y1) in original pixels
    "lostfound": [(0, 1860, 1272, 2440)],   # photos and names of real reports
}


def rounded(im, r):
    mask = Image.new("L", im.size, 0)
    ImageDraw.Draw(mask).rounded_rectangle((0, 0, im.width, im.height), r, fill=255)
    out = Image.new("RGBA", im.size, (0, 0, 0, 0))
    out.paste(im, (0, 0), mask)
    return out


def frame(name):
    im = Image.open(os.path.join(SRC, name + ".png")).convert("RGB")
    for box in BLUR.get(name, []):
        region = im.crop(box).filter(ImageFilter.GaussianBlur(28))
        im.paste(region, box[:2])
    im = im.crop((0, TOP, im.width, BOTTOM))
    bezel = 34
    body = Image.new("RGBA", (im.width + 2 * bezel, im.height + 2 * bezel), (0, 0, 0, 0))
    ImageDraw.Draw(body).rounded_rectangle((0, 0, body.width - 1, body.height - 1), 120, fill=(24, 28, 36, 255))
    body.alpha_composite(rounded(im.convert("RGBA"), 88), (bezel, bezel))
    body = body.resize((body.width // 2, body.height // 2), Image.LANCZOS)
    body.save(os.path.join(OUT, name + ".png"))


for n in ["home", "report", "map", "incidents", "lostfound", "comm", "profile"]:
    frame(n)
print("ok")
