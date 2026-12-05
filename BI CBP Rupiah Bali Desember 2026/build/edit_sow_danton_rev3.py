"""Danton SoW rev3 (5 Des 2026): small fixes on top of rev2, nothing else changes.

1. Fee sentence: missing comma, and it now names the handout his fee pays for (RAB line C3, Rp5jt).
2. Deliverables and Ruang Lingkup list the handout (due 9 Des).
3. Revisi clause added before Penyelesaian Pekerjaan, as in Dicky's and Ribka's SoWs.

usage: python edit_sow_danton_rev3.py rev2.docx rev3.docx
"""
import copy
import sys

import docx

SRC, OUT = sys.argv[1:3]
D = docx.Document(SRC)


def one(prefix):
    hits = [p for p in D.paragraphs if p.text.strip().startswith(prefix)]
    assert len(hits) == 1, (prefix, len(hits))
    return hits[0]


def replace_in(p, old, new):
    for r in p.runs:
        if old in r.text:
            r.text = r.text.replace(old, new)
            return
    raise SystemExit(f"not found in one run: {old!r}")


HANDOUT = "handout contoh kerangka pesan dan identitas visual"

# 1. fee sentence
replace_in(one("Rp15.600.000,-"), "mencakup penyusunan bahan paparan penyampaian materi sebagai narasumber",
           f"mencakup penyusunan bahan paparan, penyusunan {HANDOUT}, penyampaian materi sebagai narasumber")

# 2a. deliverables
replace_in(one("Deliverables Narasumber:"), "1 dokumen bahan tayang, ", f"1 dokumen bahan tayang, 1 {HANDOUT}, ")

# 2b. scope table: new row after "Penyusunan Bahan Paparan"
tbl = next(t for t in D.tables if t.rows[0].cells[0].text.strip() == "Komponen Pekerjaan")
src_row = next(r for r in tbl.rows if r.cells[0].text.strip() == "Penyusunan Bahan Paparan")
new_tr = copy.deepcopy(src_row._tr)
src_row._tr.addnext(new_tr)
new_row = next(r for r in tbl.rows if r._tr is new_tr)
for cell, text in zip(new_row.cells, ("Penyusunan Handout",
                                      "Menyusun contoh kerangka pesan dan identitas visual sebagai handout bagi peserta "
                                      "diskusi panel",
                                      "9 Desember 2026")):
    paras = cell.paragraphs
    for extra in paras[1:]:
        extra._p.getparent().remove(extra._p)
    runs = paras[0].runs
    runs[0].text = text
    for r in runs[1:]:
        r.text = ""

# 3. Revisi clause, cloned from Penyelesaian Pekerjaan so it keeps the same formatting
pen = one("Penyelesaian Pekerjaan:")
rev = copy.deepcopy(pen._p)
pen._p.addprevious(rev)
rp = docx.text.paragraph.Paragraph(rev, pen._parent)
rp.runs[0].text = "Revisi: "
rp.runs[1].text = ("Narasumber bersedia melakukan penyesuaian yang wajar terhadap bahan paparan dan handout "
                   "berdasarkan masukan dari Teman Journey, sepanjang masih berada dalam ruang lingkup pekerjaan yang "
                   "telah disepakati.")
for r in rp.runs[2:]:
    r.text = ""

D.save(OUT)
print("saved", OUT)
