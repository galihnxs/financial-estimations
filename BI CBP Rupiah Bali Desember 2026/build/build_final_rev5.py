"""Final proposal, rev 5 (4-5 Des 2026): contract agreed at Rp150jt and Ribka Lemuel added as narasumber pendamping
for Sesi 7 (her skills complement Danton's; Danton stays the lead for the topic, Galih 5 Des).

Patches the two Final proposals in place instead of rebuilding them, because the Final files carry hand edits that
build_proposal.py does not reproduce (budget bullets such as "Modul Narasumber Sesi 6", the refreshed table of contents).

Both versions:   Sesi 7 row of the narasumber table, Sesi 7 row of the 11 Des agenda, and a new page after the Sesi 7
                 page ("Sesi 7: Narasumber Pendamping") with how her skills complement Danton's, her topics and her card.
                 She is a narasumber, so like the other narasumber she is not on the Tim Pelaksana page.
Priced only:     price card, budget (Komponen 1 head counts, Ribka bullet, subtotals, total),
                 personnel note, termin, Ketentuan.
All amounts come from rab_data, so the proposal matches the RAB workbooks.

usage: python build_final_rev5.py <final_priced.docx> <final_censored.docx>   (files are rewritten in place)
"""
import copy
import sys
from pathlib import Path

import docx
from docx.shared import Cm, Pt

sys.path.insert(0, str(Path(__file__).resolve().parent))
import rab_data as R  # noqa: E402
from build_final import add_runs, find_table, find_table_with, new_par, page_break_before, par, set_cell  # noqa: E402

HERE = Path(__file__).resolve().parent
CARD = HERE / "narasumber_pendamping_sesi7_ribka.png"


def rupiah(n):
    return "Rp" + f"{round(n):,}".replace(",", ".")


def set_runs(p, text, keep=1):
    """Keep the first `keep` runs, put `text` in the next run and drop the rest (keeps that run's formatting)."""
    runs = p.runs
    runs[keep].text = text
    for r in runs[keep + 1:]:
        r._r.getparent().remove(r._r)


def replace(p, old, new):
    assert len(p.runs) == 1 and old in p.text, (old, [r.text for r in p.runs])
    p.runs[0].text = p.runs[0].text.replace(old, new)


def cell_par(cell, startswith):
    hits = [p for p in cell.paragraphs if p.text.startswith(startswith)]
    assert len(hits) == 1, (startswith, len(hits))
    return hits[0]


def clone_after(p, text):
    """Copy paragraph p (formatting included), put it right after p, with `text` in its first run only."""
    el = copy.deepcopy(p._p)
    p._p.addnext(el)
    q = docx.text.paragraph.Paragraph(el, p._parent)
    set_runs(q, text, keep=0)
    return q


def both(d):
    # narasumber table: Ribka under Danton
    t = find_table(d, "Sesi")
    cell = next(r.cells[2] for r in t.rows if "Danton" in r.cells[2].text)
    clone_after(cell_par(cell, "Tenaga ahli brand strategist"), "Didampingi Ribka Lemuel (Strategy Associate), narasumber pendamping")

    # 11 Des agenda: Sesi 7 role
    t = find_table_with(d, "Waktu", "Sesi 7:")
    row = next(r for r in t.rows if r.cells[1].text.startswith("Sesi 7:"))
    set_cell(row.cells[2], "Narasumber utama dan pendamping dari kami, notulensi")

    # A page of its own right after Danton's Sesi 7 page, in the same format as the Sesi 6-8 pages. The Sesi 7 page
    # itself stays exactly as sent to BI.
    last = par(d, "4.\tKaitan Brand Audit")
    img = docx.text.paragraph.Paragraph(last._p.getnext(), last._parent)
    assert img.text == "" and len(img._p.xpath(".//wp:extent")) == 1, "Danton's card is not right after the Sesi 7 topics"
    body_t = par(d, "Program Cinta, Bangga, Paham (CBP) Rupiah 2027 perlu")   # justified blue body text
    head_t = par(d, "Tahap 1: survei dan FGD KPwDN")                            # bold blue sub-heading
    h = new_par(img._p, head_t)
    add_runs(h, [("Sesi 7: Narasumber Pendamping", "b")], size=16)
    page_break_before(h)
    anchor = h._p
    for runs in (
        [("Waktu: ", "b"), ("Jumat, 11 Desember 2026, 10.30-11.45 WITA", "")],
        [("Deskripsi: ", "b"), ("Sesi 7 dipimpin oleh ", ""), ("Danton Sihombing, MFA", "b"),
         (" sebagai narasumber utama, didampingi ", ""), ("Ribka Lemuel", "b"),
         (" (Strategy Associate) sebagai narasumber pendamping yang melengkapi keahlian narasumber utama dari sisi yang "
          "berbeda. Danton membawa perspektif komunikasi visual dan identitas merek, sedangkan Ribka membawa perspektif "
          "strategi merek dari sisi bisnis dan konsumen, berbekal 15 tahun pengalaman di agensi dan korporasi lokal maupun "
          "global (Landor Associates, Publicis Groupe, McCann WorldGroup, dan FKS Group) dalam menangani merek konsumen "
          "berskala nasional. Dengan dua sudut pandang ini, peserta memperoleh gambaran brand audit dan strategi yang "
          "utuh, dari identitas dan pesan hingga audiens yang dituju. Alur dan pembagian materi disepakati bersama "
          "narasumber utama.", "")],
        [("Pokok Bahasan Narasumber Pendamping (dapat disesuaikan bersama narasumber utama):", "b")],
    ):
        p = new_par(anchor, body_t)
        p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(4), Pt(6)
        add_runs(p, runs, size=11)
        anchor = p._p
    for i, item in enumerate([
        "Membaca persepsi dan perilaku audiens lintas segmen (anak, pemuda, masyarakat) terhadap Rupiah, dan apa "
        "artinya bagi pesan CBP Rupiah",
        "Menghubungkan temuan brand audit dengan tujuan program dan indikator yang dapat diukur",
        "Menjaga pesan tetap terintegrasi di semua titik kontak, dengan contoh kampanye merek konsumen berskala nasional",
    ], 1):
        p = new_par(anchor, body_t)
        pf = p.paragraph_format
        pf.space_before, pf.space_after = Pt(0), Pt(2)
        pf.left_indent, pf.first_line_indent = Cm(0.9), Cm(-0.6)
        pf.tab_stops.add_tab_stop(Cm(0.9))
        add_runs(p, [(f"{i}.\t", ""), (item, "")])
        anchor = p._p
    card = new_par(anchor, body_t)
    card.alignment = 1
    card.paragraph_format.space_before = Pt(4)
    card.add_run().add_picture(str(CARD), width=Cm(14.0))   # same width as the narasumber cards


def priced(d):
    s = R.summary()
    price = rupiah(s["price"])

    # price card
    cell = find_table(d, "KEGIATAN").rows[0].cells[4]
    set_cell(cell, price, par=1)

    # budget
    t = find_table(d, "Komponen")
    comps = R.proposal_components()
    assert [c[0] for c in comps] == ["OPS", "D11", "D12"] and len(t.rows) == 5
    c1 = t.rows[1].cells[1]
    set_runs(cell_par(c1, "•  Tiket pesawat"), "•  Tiket pesawat pulang-pergi Jakarta-Bali: 7 orang (3 tim Teman Journey, "
             "3 narasumber, dan 1 narasumber pendamping), pulang-pergi", keep=0)
    set_runs(cell_par(c1, "•  Transportasi lokal"), "•  Transportasi lokal Bali: 7 orang, bandara ke hotel pulang-pergi",
             keep=0)
    c2 = t.rows[2].cells[1]
    src = cell_par(c2, "•  Narasumber tenaga ahli")   # Danton's bullet: "•  " run, then the text runs
    el = copy.deepcopy(src._p)
    cell_par(c2, "Modul Narasumber Sesi 7")._p.addnext(el)
    set_runs(docx.text.paragraph.Paragraph(el, src._parent), "Narasumber pendamping Sesi 7 (strategy associate): 1 orang",
             keep=1)
    for i, (_k, _t, _n, _items, amt) in enumerate(comps, start=1):
        set_cell(t.rows[i].cells[2], rupiah(amt))
    set_cell(t.rows[4].cells[2], price)

    n_people = sum(n for _, n in R.PERSONNEL)
    p = par(d, "Total personel yang dibiayai")
    set_runs(p, f"Total personel yang dibiayai: {n_people} orang, terdiri dari "
             + ", ".join(f"{n} {who}" for who, n in R.PERSONNEL[:-1]) + f", dan {R.PERSONNEL[-1][1]} "
             f"{R.PERSONNEL[-1][0]}. Tiket pesawat dan transportasi lokal mencakup 7 orang yang berangkat ke Bali, yaitu "
             "3 fasilitator, 3 narasumber, dan 1 narasumber pendamping.", keep=0)

    # termin
    t = find_table(d, "Termin")
    for row, (_n, _w, amt) in zip(t.rows[1:3], R.instalments()):
        set_cell(row.cells[2], rupiah(amt))
    set_cell(t.rows[3].cells[2], price)

    replace(par(d, "Tiket pesawat pulang-pergi Jakarta-Bali dan transportasi lokal"),
            "untuk 3 tim Teman Journey dan 3 narasumber", "untuk 3 tim Teman Journey, 3 narasumber, dan 1 "
                                                         "narasumber pendamping")


def check(d, censored):
    text = "\n".join([p.text for p in d.paragraphs] + [c.text for t in d.tables for r in t.rows for c in r.cells])
    assert "Ribka Lemuel" in text and "asilitator pendamping Sesi 7" not in text
    assert "119.977.000" not in text and "98.461.000" not in text
    if not censored:
        assert rupiah(R.CONTRACT_PRICE) in text and "Rp128.484.000" in text


if __name__ == "__main__":
    for path, censored in ((sys.argv[1], False), (sys.argv[2], True)):
        d = docx.Document(path)
        assert "Ribka" not in "".join(p.text for p in d.paragraphs), f"{path} already has Ribka: start from rev 4"
        both(d)
        if not censored:
            priced(d)
        check(d, censored)
        d.save(path)
        print("saved", path)
