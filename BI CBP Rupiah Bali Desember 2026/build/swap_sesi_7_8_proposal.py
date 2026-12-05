"""Session swap on 11 Des (Galih 5 Des 2026): Ulfah moves to Sesi 7 (10.30-11.45), Danton with Ribka to Sesi 8
(13.45-15.45, a 2-hour slot). Patches a Final proposal (priced or harga disamarkan) in place.

- every "Sesi 7" becomes "Sesi 8" and the other way round (each number always meant one speaker);
- narasumber table and 11 Des agenda: rows reordered, times updated; 11 Des now ends 15.45;
- Jeda line: the 15.15 coffee break and the evening ISHOMA no longer apply;
- session pages: Ulfah's page moves before Danton's and Ribka's;
- profile cards: Danton's and Ulfah's cards have their session digit swapped (build/narasumber_danton_sesi8.png,
  build/narasumber_ulfah_sesi7.png), Ribka's card is rebuilt as Sesi 8 by make_card_ribka.py.

usage: python swap_sesi_7_8_proposal.py <Final ... .docx>   (in place; run once per file)
"""
import sys
from pathlib import Path

import docx
from docx.oxml.ns import qn
from docx.table import Table

HERE = Path(__file__).resolve().parent
F = sys.argv[1]
D = docx.Document(F)
BODY = D.element.body


def text(el):
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def els():
    return list(BODY.iterchildren())


def find_p(prefix):
    hits = [e for e in els() if e.tag == qn("w:p") and text(e).startswith(prefix)]
    assert len(hits) == 1, (prefix, len(hits))
    return hits[0]


def sub(el, old, new):
    n = 0
    for t in el.iter(qn("w:t")):
        if t.text and old in t.text:
            n += 1
            t.text = t.text.replace(old, new)
    assert n == 1, (old, n, text(el)[:100])


assert text(find_p("Sesi 8: Best Practice")), "already swapped?"

# ---------------------------------------------------------------- 1. swap the session numbers everywhere
for t in BODY.iter(qn("w:t")):
    if t.text and ("Sesi 7" in t.text or "Sesi 8" in t.text):
        t.text = t.text.replace("Sesi 7", "\x00").replace("Sesi 8", "Sesi 7").replace("\x00", "Sesi 8")

# ---------------------------------------------------------------- 2. narasumber table
nt = next(Table(e, D) for e in els() if e.tag == qn("w:tbl") and Table(e, D).rows[0].cells[0].text.strip() == "Sesi"
          and Table(e, D).rows[0].cells[2].text.strip() == "Narasumber")
danton = next(r for r in nt.rows if "Danton" in r.cells[2].text)
ulfah = next(r for r in nt.rows if "Ulfah" in r.cells[2].text)
danton._tr.addprevious(ulfah._tr)                       # Ulfah's row now comes first
sub(ulfah.cells[0]._tc, "8", "7")
sub(danton.cells[0]._tc, "7", "8")
sub(ulfah.cells[1]._tc, "13.45-15.15 WITA", "10.30-11.45 WITA")
sub(danton.cells[1]._tc, "10.30-11.45 WITA", "13.45-15.45 WITA")

# ---------------------------------------------------------------- 3. 11 Des agenda
ag = next(Table(e, D) for e in els() if e.tag == qn("w:tbl") and "Sesi 6: Kajian" in text(e)
          and Table(e, D).rows[0].cells[0].text.strip() == "Waktu")
danton = next(r for r in ag.rows if r.cells[1].text.startswith("Sesi 8: Strategi pesan"))
ulfah = next(r for r in ag.rows if r.cells[1].text.startswith("Sesi 7: Praktik baik"))
danton._tr.addprevious(ulfah._tr)
sub(ulfah.cells[0]._tc, "13.45-15.15", "10.30-11.45")
sub(danton.cells[0]._tc, "10.30-11.45", "13.45-15.45")

# ---------------------------------------------------------------- 4. day length and breaks
wt = next(e for e in els() if e.tag == qn("w:tbl") and "Masukan top-down: masukan tenaga ahli" in text(e))
sub(wt, "08.30-15.00", "08.30-15.45")
jeda = find_p("Jeda: coffee break 10.15-10.30")
ts = [t for t in jeda.iter(qn("w:t")) if t.text]
ts[0].text = "Jeda: coffee break 10.15-10.30, ISHOMA termasuk Salat Jumat 11.45-13.45."
for t in ts[1:]:
    t.text = ""
sub(find_p("Waktu: Jumat, 11 Desember 2026, 10.30-11.45 WITA"), "10.30-11.45 WITA", "13.45-15.45 WITA")  # Ribka's page

# ---------------------------------------------------------------- 5. move Ulfah's page before Danton's
start = find_p("Sesi 7: Best Practice")
stop = find_p("Sabtu, 12 Desember 2026: Masukan")
block, e = [], start
while e is not stop:
    block.append(e)
    e = e.getnext()
danton_head = find_p("Sesi 8: Brand Audit dan Strategi")
for b in block:
    danton_head.addprevious(b)


# ---------------------------------------------------------------- 6. profile cards
def card_after(head_prefix):
    e = find_p(head_prefix)
    while not e.findall(".//" + qn("w:drawing")):
        e = e.getnext()
    rid = e.find(".//" + qn("a:blip")).get(qn("r:embed"))
    return D.part.related_parts[rid]


for head, png in (("Sesi 8: Brand Audit dan Strategi", "narasumber_danton_sesi8.png"),
                  ("Sesi 8: Narasumber Pendamping", "narasumber_pendamping_sesi8_ribka.png"),
                  ("Sesi 7: Best Practice", "narasumber_ulfah_sesi7.png")):
    card_after(head)._blob = (HERE / png).read_bytes()

# ---------------------------------------------------------------- checks: order of the session pages
order = [text(e)[:30] for e in els() if e.tag == qn("w:p") and text(e).startswith(("Sesi 6 :", "Sesi 7:", "Sesi 8:"))]
assert [o[:6] for o in order] == ["Sesi 6", "Sesi 7", "Sesi 8", "Sesi 8"], order
D.save(F)
print("patched", F, "|", order)
