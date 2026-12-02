"""Crop activity photos into strips for the proposal. Sources in ../source/photos.
The BI photos come from a 596px Canva page preview (export is blocked), so they are upscaled and sharpened."""
from PIL import Image, ImageFilter
import os
SRC = os.path.join(os.path.dirname(__file__), "..", "source", "photos")
OUT = os.path.dirname(__file__)

def strip(images, height, gap, out):
    ims = [im.resize((round(im.width * height / im.height), height), Image.LANCZOS) for im in images]
    w = sum(i.width for i in ims) + gap * (len(ims) - 1)
    canvas = Image.new("RGB", (w, height), "white")
    x = 0
    for im in ims:
        canvas.paste(im, (x, 0))
        x += im.width + gap
    canvas.save(out, quality=92)
    print(out, canvas.size)

# Canva page 24 element boxes on a 1920 wide page
page = Image.open(os.path.join(SRC, "canva_p24_dokumentasi_thumb.png")).convert("RGB")
k = page.width / 1920
boxes = [(42.7, 380.4, 410.8, 515.8), (511.8, 373.3, 351.4, 626.2), (910.0, 373.3, 412.5, 626.2), (1394.4, 366.1, 401.0, 605.9)]
bi = []
for l, t, w, h in boxes:
    c = page.crop((round(l * k) + 1, round(t * k) + 1, round((l + w) * k) - 1, round((t + h) * k) - 1))
    c = c.resize((c.width * 4, c.height * 4), Image.LANCZOS).filter(ImageFilter.UnsharpMask(radius=2, percent=80, threshold=2))
    bi.append(c)
strip(bi, 760, 24, os.path.join(OUT, "photo_bi_duta_muda.jpg"))

tr = [Image.open(os.path.join(SRC, f)).convert("RGB") for f in ("pelatihan_guru_kemendikdasmen.png", "pelatihan_ballroom.png")]
strip(tr, 700, 18, os.path.join(OUT, "photo_pelatihan.jpg"))
