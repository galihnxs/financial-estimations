"""SoW rev4 (5 Des 2026): Danton + Ribka move from Sesi 7 to Sesi 8 (13.45-15.45), Ulfah moves to Sesi 7 (10.30-11.45).

Ribka: follows the version Galih pasted on 5 Des (title "Narasumber Pendamping Pakar Komunikasi dan Branding", Danton as
"Pakar Komunikasi dan Branding", the catch-all duty line, "Pendekatan Fasilitasi", no fee table, new referral wording),
plus the spots that version still had as Sesi 7, and the 11 Des end time 15.45. Price stays Rp5.600.000 and the date
stays Sabtu, 12 Desember 2026.
Danton: same swap (rundown, session number, 2-hour slot), rundown ends at Sesi 8 like Ribka's, new referral wording.

usage: python edit_sow_rev4_sesi8.py ribka|danton in.docx out.docx
"""
import copy
import re
import sys

import docx
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

KEY, SRC, OUT = sys.argv[1:4]
D = docx.Document(SRC)
BODY = D.element.body


def ptext(el):
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def paras():
    return [Paragraph(el, D) for el in BODY.iterchildren() if el.tag == qn("w:p")]


def one(pred):
    hits = [p for p in paras() if pred(ptext(p._p))]
    assert len(hits) == 1, len(hits)
    return hits[0]


def sub(el, old, new, count=1):
    """Replace old with new inside one w:t of el (the text must not be split over runs)."""
    n = 0
    for t in el.iter(qn("w:t")):
        if t.text and old in t.text:
            n += t.text.count(old)
            t.text = t.text.replace(old, new)
    assert n == count, (old, n, ptext(el)[:120])


def set_cell(cell, text):
    ps = cell.paragraphs
    for extra in ps[1:]:
        extra._p.getparent().remove(extra._p)
    ts = list(ps[0]._p.iter(qn("w:t")))
    ts[0].text = text
    for t in ts[1:]:
        t.text = ""


def tables():
    return [Table(el, D) for el in BODY.iterchildren() if el.tag == qn("w:tbl")]


REFERRAL_OLD = ("Program Management, Counseling Psychology, Behavioural Change, Assessment, serta unit bisnis berjalan milik "
                "Teman Journey,")
REFERRAL_NEW = ("Program Management, Educational and Psychological Counseling, Intervensi termasuk Pelatihan dan Workshop "
                "yang bertujuan untuk terjadinya Behavioural Change, Educational and Psychological Assessment, serta layanan "
                "lain yang disediakan Teman Journey,")
ULFAH_ROW = ("Sesi 7: Best practice kampanye dan program publik berskala nasional oleh Ulfah Mahmudah, M.Psi. "
             "(Kemendikdasmen)")
WAKTU_NEW = "Jumat, 11 Desember 2026, 13.45-15.45 WITA (Paparan 45-60 menit, sesi diskusi 60 menit)"

# ---------------------------------------------------------------- rundown swap (both)
rundown = next(t for t in tables() if t.rows[0].cells[0].text.strip() == "Waktu")
rows = {r.cells[0].text.strip().replace(" ", "").replace("–", "-"): r for r in rundown.rows}
danton_row_text = rows["10.30-11.45"].cells[1].text
assert danton_row_text.startswith("Sesi 7"), danton_row_text
if KEY == "ribka":
    danton_new = ("Sesi 8: Brand audit dan strategi oleh Danton Sihombing, MFA (pakar branding), didampingi Ribka Lemuel "
                  "(Narasumber pendamping)")
else:
    danton_new = ("Sesi 8: " + danton_row_text.split(": ", 1)[1].rstrip() + ", didampingi Ribka Lemuel (narasumber "
                  "pendamping)")
set_cell(rows["10.30-11.45"].cells[1], ULFAH_ROW)
set_cell(rows["13.45-15.15"].cells[0], "13.45-15.45" if KEY == "ribka" else "13.45 – 15.45")
set_cell(rows["13.45-15.15"].cells[1], danton_new)
# the old 15.15 coffee break and the evening panel no longer fit the 2-hour slot; end the rundown at Sesi 8
for k in ("15.15-15.30", "15.30-17.30", "17.30-19.30", "19.30-21.00"):
    if k in rows:
        rows[k]._tr.getparent().remove(rows[k]._tr)

# ---------------------------------------------------------------- every other "Sesi 7" is Danton's session -> Sesi 8
rundown_el = rundown._tbl
for t in BODY.iter(qn("w:t")):
    if t.text and "Sesi 7" in t.text:
        anc = t.getparent()
        while anc is not None and anc is not rundown_el:
            anc = anc.getparent()
        if anc is None:
            t.text = t.text.replace("Sesi 7", "Sesi 8")

# ---------------------------------------------------------------- referral wording (both)
sub(one(lambda s: s.startswith("2. Prinsip Kolaborasi"))._p, REFERRAL_OLD, REFERRAL_NEW)

if KEY == "ribka":
    TITLE = "Narasumber Pendamping Pakar Komunikasi dan Branding"
    sub(one(lambda s: s == "Narasumber Pendamping Sesi 8")._p, "Narasumber Pendamping Sesi 8", TITLE)
    sig = next(t for t in tables() if t.rows[0].cells[0].text.strip() == "Teman Journey")
    set_cell(sig.rows[0].cells[1], TITLE)
    sub(one(lambda s: s.startswith("Teman Journey mengundang Ribka"))._p, "(Pakar Branding)",
        "(Pakar Komunikasi dan Branding)")
    # catch-all duty after the last Tujuan Penugasan bullet, as a plain paragraph
    last_bullet = one(lambda s: "Merangkum temuan dan masukan peserta dari Sesi 8" in s)
    plain = one(lambda s: s.startswith("Teman Journey mengundang Ribka"))
    new = copy.deepcopy(plain._p)
    for r in new.findall(qn("w:r"))[1:]:
        new.remove(r)
    new.find(qn("w:r")).find(qn("w:t")).text = "Serta tugas lain yang mendukung luaran Narasumber Pakar Komunikasi dan Branding."
    for rpr in new.iter(qn("w:rPr")):
        for b in rpr.findall(qn("w:b")) + rpr.findall(qn("w:bCs")):
            rpr.remove(b)
    last_bullet._p.addnext(new)
    sub(one(lambda s: s == "Pendekatan Penyampaian")._p, "Pendekatan Penyampaian", "Pendekatan Fasilitasi")
    sub(one(lambda s: s.startswith("Keberhasilan Program CBP"))._p, "08.30-15.00", "08.30-15.45")
    sub(one(lambda s: s.startswith("Waktu: Jumat, 11 Desember 2026"))._p, "Jumat, 11 Desember 2026, 10.30-11.45 WITA",
        WAKTU_NEW)
    # fee: sentence only, no breakdown table (amount unchanged)
    fee = one(lambda s: "Rp5.600.000,-" in s)
    sub(fee._p, ", dengan rincian berikut.", ".")
    fee_tbl = next(t for t in tables() if t.rows[0].cells[0].text.strip() == "Komponen")
    fee_tbl._tbl.getparent().remove(fee_tbl._tbl)
else:
    w = one(lambda s: s.startswith("Waktu: "))
    ts = [t for t in w._p.iter(qn("w:t")) if t.text]
    assert re.sub(r"\s+", " ", ptext(w._p)).strip().startswith("Waktu: Jumat, 11 Desember 2026"), ptext(w._p)
    ts[-1].text = WAKTU_NEW if len(ts) > 1 else "Waktu: " + WAKTU_NEW
    for t in ts[1:-1]:
        t.text = ""
    sub(one(lambda s: s.startswith("Paparan Narasumber menjadi bahan bagi diskusi panel (Sesi 9-10)"))._p,
        "bahan bagi diskusi panel (Sesi 9-10) untuk", "bahan bagi Teman Journey dan Tim DPU untuk")
    # keep the fee heading and "Total Biaya:" on the same page as the amount
    for pref in ("5. Biaya & Jadwal Pembayaran", "Total Biaya:"):
        one(lambda s, pref=pref: s.strip().startswith(pref)).paragraph_format.keep_with_next = True

# ---------------------------------------------------------------- checks
full = "\n".join(ptext(el) for el in BODY.iter(qn("w:p")))
assert "Counseling Psychology" not in full
assert "Sesi 9" not in full and "Sesi 10" not in full, "evening panel still mentioned"
outside = [ptext(p._p) for p in paras() if "Sesi 7" in ptext(p._p)]
assert not outside, outside
D.save(OUT)
print("saved", OUT)
