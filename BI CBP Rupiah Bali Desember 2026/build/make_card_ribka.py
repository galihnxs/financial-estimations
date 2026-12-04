"""Profile card for Ribka Lemuel (fasilitator pendamping Sesi 7), in the same layout as the narasumber cards.

Starts from narasumber_sesi7.png (Danton's card), keeps its background, banner and logo, and replaces the banner word,
photo, caption and text. Photo and bio come from source/photos/ribka_lemuel_profil.jpg (her profile, 4 Des 2026).
Uses PyMuPDF only (no Pillow).

usage: python make_card_ribka.py   -> writes fasilitator_sesi7_ribka.png
"""
from pathlib import Path

import pymupdf

HERE = Path(__file__).resolve().parent
BASE = HERE / "narasumber_sesi7.png"
PHOTO = HERE.parent / "source" / "photos" / "ribka_lemuel_profil.jpg"
OUT = HERE / "fasilitator_sesi7_ribka.png"
FONTS = Path(r"C:\Windows\Fonts")
REG, BOLD = pymupdf.Font(fontfile=str(FONTS / "arial.ttf")), pymupdf.Font(fontfile=str(FONTS / "arialbd.ttf"))

BG = (253 / 255, 253 / 255, 249 / 255)
BANNER = (108 / 255, 120 / 255, 148 / 255)
RING = (94 / 255, 107 / 255, 140 / 255)
NAME = (61 / 255, 74 / 255, 107 / 255)
HEAD = (94 / 255, 107 / 255, 140 / 255)
TEXT = (68 / 255, 68 / 255, 68 / 255)

doc = pymupdf.open()
pg = doc.new_page(width=2032, height=1108)
pg.insert_image(pg.rect, filename=str(BASE))
pg.insert_font(fontname="reg", fontfile=str(FONTS / "arial.ttf"))
pg.insert_font(fontname="bold", fontfile=str(FONTS / "arialbd.ttf"))

# clear Danton's content: banner word, photo, caption, text columns
# (flat background everywhere except the banner and the logo, so no patch edges show on the faint texture)
pg.draw_rect(pymupdf.Rect(28, 84, 505, 178), color=None, fill=BANNER)
for r in ((0, 0, 1772, 62), (2000, 0, 2032, 196), (0, 196, 2032, 1108), (572, 62, 1772, 196)):
    pg.draw_rect(pymupdf.Rect(*r), color=None, fill=BG)

pg.insert_text((38, 152), "Fasilitator", fontname="bold", fontsize=66, color=(1, 1, 1))

# photo: circle crop of her profile picture inside the slate ring, as on the narasumber cards
pg.draw_circle((330, 476), 192, color=None, fill=RING)
src = pymupdf.open(str(PHOTO))
cx, cy, r = 154, 112, 68          # circle centre and radius in image pixels
k = src[0].rect.width / 1170       # page units per image pixel (the source is 1170 px wide)
size = 346
clip = pymupdf.Rect(cx - r, cy - r, cx + r, cy + r) * k
pix = src[0].get_pixmap(clip=clip, matrix=pymupdf.Matrix(size / clip.width, size / clip.height))
pix = pymupdf.Pixmap(pix, 1)   # add an alpha channel
w, h, c0 = pix.width, pix.height, pix.width / 2
alpha = bytearray()
for y in range(h):
    for x in range(w):
        d = ((x + 0.5 - c0) ** 2 + (y + 0.5 - h / 2) ** 2) ** 0.5
        alpha.append(max(0, min(255, int((c0 - d) * 255 / 1.5))))
pix.set_alpha(bytes(alpha))
pg.insert_image(pymupdf.Rect(313 - size / 2, 486 - size / 2, 313 + size / 2, 486 + size / 2), pixmap=pix)


def centered(y, text, size, font, name):
    x = 330 - font.text_length(text, fontsize=size) / 2
    pg.insert_text((x, y), text, fontname=name, fontsize=size, color=HEAD)


centered(740, "Fasilitator Pendamping Sesi 7", 29, BOLD, "bold")
centered(786, "Jumat, 11 Desember 2026", 29, BOLD, "bold")

pg.insert_text((650, 315), "Ribka Lemuel", fontname="bold", fontsize=50, color=NAME)
pg.insert_text((651, 370), "Strategy Associate, Fasilitator Pendamping Sesi 7", fontname="reg", fontsize=31,
               color=(85 / 255, 85 / 255, 85 / 255))


def wrap(text, width, size):
    words, lines, cur = text.split(), [], ""
    for wd in words:
        t = (cur + " " + wd).strip()
        if REG.text_length(t, fontsize=size) > width and cur:
            lines.append(cur)
            cur = wd
        else:
            cur = t
    return lines + [cur]


def column(x, y, blocks, width):
    for head, items in blocks:
        pg.insert_text((x, y), head, fontname="bold", fontsize=34, color=HEAD)
        y += 52
        for it in items:
            for k, line in enumerate(wrap(it, width - 22, 25.5)):
                if k == 0:
                    pg.insert_text((x + 2, y), "\u2022", fontname="reg", fontsize=25.5, color=TEXT)
                pg.insert_text((x + 22, y), line, fontname="reg", fontsize=25.5, color=TEXT)
                y += 36.5
        y += 44
    return y


column(649, 497, [("Pengalaman", [
    "15 tahun di sisi agensi dan korporasi, lokal maupun global",
    "Landor Associates (kantor Sydney)",
    "Publicis Groupe (Thailand dan Indonesia)",
    "McCann WorldGroup dan FKS Group",
    "Memandang brand dan bisnis secara holistik, dengan keyakinan bahwa kunci pertumbuhan berkelanjutan adalah tetap "
    "terintegrasi",
])], 590)
column(1297, 497, [
    ("Pendidikan", ["Master of Arts, Design Management, Northumbria University, Inggris",
                    "Sarjana Desain Komunikasi Visual, Universitas Pelita Harapan"]),
    ("Klien", ["Gudang Garam Surya, Philip Morris International, Nestle Dancow, Indomilk, Cathay Pacific, Arnotts, "
               "TVS Apache, FKS Group, dan Taro"]),
], 600)

pg.get_pixmap(dpi=72).save(str(OUT))
print("saved", OUT)
