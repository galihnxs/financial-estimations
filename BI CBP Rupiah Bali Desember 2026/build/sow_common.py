"""Shared page set-up and helpers for the narasumber SoWs (same look as build_sow_rizkita.py).

Importing this module creates one document `d` with the SoW letterhead behind every page; build one SoW per process.
"""
from pathlib import Path

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

HERE = Path(__file__).resolve().parent
LETTERHEAD = HERE / "letterhead_sow.png"
HEAD = RGBColor(0x2E, 0x55, 0x97)
INK = RGBColor(0x1F, 0x1F, 0x1F)
BODY_FONT, HEAD_FONT = "Cambria", "Calibri"


def rupiah(n):
    return "Rp" + f"{n:,.0f}".replace(",", ".")


SATUAN = ["", "satu", "dua", "tiga", "empat", "lima", "enam", "tujuh", "delapan", "sembilan", "sepuluh", "sebelas"]


def terbilang(n):
    if n < 12:
        return SATUAN[n]
    if n < 20:
        return terbilang(n - 10) + " belas"
    if n < 100:
        return terbilang(n // 10) + " puluh" + (" " + terbilang(n % 10) if n % 10 else "")
    if n < 200:
        return "seratus" + (" " + terbilang(n - 100) if n > 100 else "")
    if n < 1000:
        return terbilang(n // 100) + " ratus" + (" " + terbilang(n % 100) if n % 100 else "")
    if n < 2000:
        return "seribu" + (" " + terbilang(n - 1000) if n > 1000 else "")
    if n < 1_000_000:
        return terbilang(n // 1000) + " ribu" + (" " + terbilang(n % 1000) if n % 1000 else "")
    return terbilang(n // 1_000_000) + " juta" + (" " + terbilang(n % 1_000_000) if n % 1_000_000 else "")


# ---------------------------------------------------------------- document helpers
d = docx.Document()
sec = d.sections[0]
sec.page_width, sec.page_height = Cm(21.59), Cm(27.94)   # Letter, same as the narasumber SoWs
sec.left_margin = sec.right_margin = Cm(2.5)
sec.top_margin, sec.bottom_margin = Cm(3.6), Cm(2.9)
sec.header_distance, sec.footer_distance = Cm(1.0), Cm(0.8)

st = d.styles["Normal"]
st.font.name, st.font.size, st.font.color.rgb = BODY_FONT, Pt(11), INK
st.element.rPr.rFonts.set(qn("w:eastAsia"), BODY_FONT)
st.paragraph_format.space_after = Pt(6)
st.paragraph_format.line_spacing = 1.1


def runs(p, parts, size=None):
    for text, fmt in parts:
        r = p.add_run(text)
        r.bold = "b" in fmt or None
        r.italic = "i" in fmt or None
        if size:
            r.font.size = Pt(size)
    return p


def para(parts, align=3, after=6, size=None):
    p = d.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_after = Pt(after)
    if after <= 2:   # a short label ("Total Biaya:") stays on the page of the list or table it introduces
        p.paragraph_format.keep_with_next = True
    if isinstance(parts, str):
        parts = [(parts, "")]
    return runs(p, parts, size)


def heading(text, size=14, before=14):
    p = d.add_paragraph()
    p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(before), Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.bold, r.font.size, r.font.name, r.font.color.rgb = True, Pt(size), HEAD_FONT, HEAD
    r._r.get_or_add_rPr().get_or_add_rFonts().set(qn("w:hAnsi"), HEAD_FONT)
    return p


def bullets(items):
    for it in items:
        p = d.add_paragraph()
        p.alignment = 3
        pf = p.paragraph_format
        pf.left_indent, pf.first_line_indent, pf.space_after = Cm(0.75), Cm(-0.5), Pt(2)
        pf.tab_stops.add_tab_stop(Cm(0.75))
        runs(p, [("●\t", "")] + ([(it, "")] if isinstance(it, str) else it))
    d.paragraphs[-1].paragraph_format.space_after = Pt(8)


def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear"); sh.set(qn("w:color"), "auto"); sh.set(qn("w:fill"), fill)
    tcPr.append(sh)


def table(rows, widths, header_fill="FFFFFF", band="DCE6F2", bold_first_col=True, right=()):
    t = d.add_table(rows=len(rows), cols=len(rows[0]))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            c = t.cell(i, j)
            c.width = Cm(widths[j])
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.alignment = 2 if j in right else 0
            for k, line in enumerate(str(val).split("\n")):
                if k:
                    p = c.add_paragraph(); p.paragraph_format.space_after = Pt(0); p.alignment = 2 if j in right else 0
                r = p.add_run(line)
                r.font.size = Pt(10)
                r.bold = i == 0 or (bold_first_col and j == 0) or (i == len(rows) - 1 and "TOTAL" in str(row[0])) or None
            if i == 0:
                shade(c, header_fill)
            elif i % 2 == 1 and band:
                shade(c, band)
    for i, row in enumerate(t.rows):   # keep the table on one page and never split a row
        trPr = row._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        if i < len(t.rows) - 1:
            for c in row.cells:
                for p in c.paragraphs:
                    p.paragraph_format.keep_with_next = True
    d.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


# ---------------------------------------------------------------- letterhead behind every page (as in build_proposal)
def to_anchor(inline, w_emu, h_emu):
    anc = OxmlElement("wp:anchor")
    for k, v in (("distT", "0"), ("distB", "0"), ("distL", "0"), ("distR", "0"), ("simplePos", "0"),
                 ("relativeHeight", "1"), ("behindDoc", "1"), ("locked", "1"), ("layoutInCell", "1"),
                 ("allowOverlap", "1")):
        anc.set(k, v)
    sp = OxmlElement("wp:simplePos"); sp.set("x", "0"); sp.set("y", "0"); anc.append(sp)
    for tag, rel in (("wp:positionH", "page"), ("wp:positionV", "page")):
        pos = OxmlElement(tag); pos.set("relativeFrom", rel)
        off = OxmlElement("wp:posOffset"); off.text = "0"; pos.append(off); anc.append(pos)
    ext = OxmlElement("wp:extent"); ext.set("cx", str(w_emu)); ext.set("cy", str(h_emu)); anc.append(ext)
    ee = OxmlElement("wp:effectExtent")
    for k in ("l", "t", "r", "b"):
        ee.set(k, "0")
    anc.append(ee)
    anc.append(OxmlElement("wp:wrapNone"))
    for tag in ("wp:docPr", "wp:cNvGraphicFramePr", "a:graphic"):
        child = inline.find(qn(tag))
        if child is not None:
            anc.append(child)
    inline.getparent().replace(inline, anc)


hp = sec.header.paragraphs[0]
pic = hp.add_run()
pic.add_picture(str(LETTERHEAD), width=sec.page_width, height=sec.page_height)
to_anchor(pic._r.find(".//" + qn("wp:inline")), sec.page_width, sec.page_height)
