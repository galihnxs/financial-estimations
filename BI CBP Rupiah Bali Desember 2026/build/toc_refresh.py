"""Write real page numbers into a proposal's table of contents, read from a PDF rendering of the same file.

Word refreshes the TOC when the file is opened (updateFields), but a PDF exported without Word (LibreOffice on Windows)
keeps the cached numbers. This reads where each TOC heading lands in the PDF and writes that number into the cache.
The cover has no page number, so the printed number is the PDF page minus one.

usage: python toc_refresh.py <file.docx> <rendered.pdf>
"""
import sys
import warnings

import docx
from docx.oxml.ns import qn

warnings.filterwarnings("ignore")
import pymupdf  # noqa: E402

src, pdf = sys.argv[1], sys.argv[2]
d = docx.Document(src)
pages = [[ln.strip() for ln in pg.get_text().splitlines()] for pg in pymupdf.open(pdf)]
toc_page = next(i for i, lines in enumerate(pages) if "Daftar Isi" in lines)

sdt = d.element.body.find(qn("w:sdt"))
changed = []
for p in sdt.iter(qn("w:p")):
    texts = list(p.iter(qn("w:t")))
    if len(texts) < 2:
        continue
    title = "".join(t.text for t in texts[:-1]).strip()
    hit = next((i for i, lines in enumerate(pages) if i > toc_page and title in lines), None)
    if hit is None:
        print("not found, kept:", title)
        continue
    printed = str(hit)   # PDF page index (0-based) = printed number, because the cover is unnumbered
    if texts[-1].text != printed:
        changed.append(f"{title}: {texts[-1].text} -> {printed}")
        texts[-1].text = printed
d.save(src)
print("\n".join(changed) or "TOC already correct")
