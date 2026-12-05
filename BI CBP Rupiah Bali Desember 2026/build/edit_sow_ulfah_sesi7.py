"""Ulfah's SoW after the 5 Des session swap: she moves to Sesi 7 (10.30-11.45), Danton with Ribka to Sesi 8 (13.45-15.45).

Same changes as Danton's rev4: session numbers swapped, rundown rows reordered and ended at Sesi 8 (the old 15.15
coffee break and the Sesi 9-10 panel no longer fit), Annex B no longer points to the panel. Fee, date and the rest of
her SoW unchanged. Section 6 (referral terms) is not added: she is an ASN at Kemendikdasmen.

usage: python edit_sow_ulfah_sesi7.py in.docx out.docx
"""
import sys

import docx
from docx.oxml.ns import qn
from docx.table import Table

SRC, OUT = sys.argv[1:3]
D = docx.Document(SRC)
BODY = D.element.body


def text(el):
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def set_cell(cell, value):
    ts = [t for t in cell._tc.iter(qn("w:t"))]
    ts[0].text = value
    for t in ts[1:]:
        t.text = ""


def sub_p(prefix, old, new):
    hits = [p for p in D.paragraphs if p.text.startswith(prefix)]
    assert len(hits) == 1, (prefix, len(hits))
    n = 0
    for t in hits[0]._p.iter(qn("w:t")):
        if t.text and old in t.text:
            t.text = t.text.replace(old, new)
            n += 1
    assert n == 1, (old, n)


for t in BODY.iter(qn("w:t")):
    if t.text and ("Sesi 7" in t.text or "Sesi 8" in t.text):
        t.text = t.text.replace("Sesi 7", "\x00").replace("Sesi 8", "Sesi 7").replace("\x00", "Sesi 8")

rd = next(Table(e, D) for e in BODY.iterchildren() if e.tag == qn("w:tbl") and "Sesi 6: Kajian" in text(e))
key = lambda r: r.cells[0].text.replace(" ", "").replace("–", "-")
rows = {key(r): r for r in rd.rows}
danton, ulfah = rows["10.30-11.45"], rows["13.45-15.15"]
assert "Danton" in danton.cells[1].text and "Ulfah" in ulfah.cells[1].text
danton._tr.addprevious(ulfah._tr)
rows["11.45-13.45"]._tr.addnext(danton._tr)   # Danton after the midday break
set_cell(ulfah.cells[0], "10.30 – 11.45")
set_cell(danton.cells[0], "13.45 – 15.45")
set_cell(danton.cells[1], danton.cells[1].text.rstrip() + ", didampingi Ribka Lemuel (narasumber pendamping)")
for k in ("15.15-15.30", "15.30-17.30", "17.30-19.30", "19.30-21.00"):
    rows[k]._tr.getparent().remove(rows[k]._tr)

sub_p("Waktu: ", "13.45 – 15.15 WITA", "10.30 – 11.45 WITA")
sub_p("Paparan Narasumber menjadi bahan bagi diskusi panel", "bahan bagi diskusi panel untuk",
      "bahan bagi Teman Journey dan Tim DPU untuk")

full = "\n".join(text(p) for p in BODY.iter(qn("w:p")))
assert "Sesi 9" not in full and "Sesi 10" not in full and "13.45 – 15.15" not in full
D.save(OUT)
print("saved", OUT)
