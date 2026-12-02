"""Re-titles the Teman Journey proposal cover for the BI CBP Rupiah 2027 design program.

Usage: python make_cover.py <cover_source_cbp.png> <cover_bsn.png> ["line 1|line 2|line 3"]
Paints over the old date and title with the cover background. The Bank Indonesia logo already in the
source's gold "prepared for" band is kept, as on the JAMPURNAS and Fit and Proper proposals.
"""
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter, ImageFont, ImageOps

src, dst = sys.argv[1], sys.argv[2]
img = Image.open(src).convert("RGB")
bg = img.getpixel((700, 260))
draw = ImageDraw.Draw(img)
draw.rectangle([30, 200, 1060, 590], fill=bg)

date_font = ImageFont.truetype("/System/Library/Fonts/Supplemental/Georgia.ttf", 54)

shadow = Image.new("RGBA", img.size, (0, 0, 0, 0))
sd = ImageDraw.Draw(shadow)
lines = sys.argv[3].split("|") if len(sys.argv) > 3 else [
    "PROPOSAL -", "Evaluasi Implementasi Program", "Cinta Bangga Paham Rupiah", "Bank Indonesia 2026"]
y0 = 300
size = 80
while True:  # shrink until the block fits the painted area (width 990, bottom above the band at 600)
    title_font = ImageFont.truetype("/System/Library/Fonts/Avenir Next.ttc", size, index=0)
    step = int(size * 1.15)
    if (max(title_font.getlength(t) for t in lines) <= 990 and y0 + step * len(lines) <= 600) or size <= 50:
        break
    size -= 2
for i, line in enumerate(lines):
    sd.text((60, y0 + i * step + 5), line, font=title_font, fill=(0, 0, 0, 90))
shadow = shadow.filter(ImageFilter.GaussianBlur(5))
img = Image.alpha_composite(img.convert("RGBA"), shadow)

draw = ImageDraw.Draw(img)
draw.text((84, 222), "Desember  2026", font=date_font, fill="white")
for i, line in enumerate(lines):
    draw.text((56, y0 + i * step), line, font=title_font, fill="white")

# Standard Teman Journey cover photos (Galih, 4 Nov 2026), in the template's three rounded frames.
# Frames: y 1215 to 1673, corner radius about 50 px. Left and right frames bleed off the page edge.
PHOTOS = Path(__file__).resolve().parents[2] / "_brand" / "cover-photos"
FRAMES = [  # photo file, frame box (x0, y0, x1, y1), mask box (corners off-canvas where the frame bleeds)
    ("1-tim-teman-journey.webp", (0, 1215, 424, 1674), (-80, 0, 424, 459)),
    ("2-pelatihan-korporat.webp", (473, 1215, 955, 1674), (0, 0, 482, 459)),
    ("3-pelatihan-kemendikdasmen.webp", (1005, 1215, 1414, 1674), (0, 0, 489, 459)),
]
img = img.convert("RGB")
for name, (x0, y0, x1, y1), mask_box in FRAMES:
    w, h = x1 - x0, y1 - y0
    photo = ImageOps.fit(Image.open(PHOTOS / name).convert("RGB"), (w, h), Image.LANCZOS, centering=(0.5, 0.4))
    mask = Image.new("L", (w, h), 0)
    ImageDraw.Draw(mask).rounded_rectangle(mask_box, radius=50, fill=255)
    img.paste(photo, (x0, y0), mask)
img.save(dst)
print("saved", dst)
