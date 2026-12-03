"""Final proposal (3 Des 2026): apply the reviewed version that was sent to BI onto our Word proposal.

The reviewed version (source/Final_Proposal sebagaimana dikirim ke BI.pdf) was edited in Google Docs and sent without
prices. This script takes our last Word proposal (rev 4) and applies every edit from that version, then writes two files:

  Final - Proposal ... 2026.docx                     with prices (budget, instalments, team, appendices)
  Final - Proposal ... 2026 (harga disamarkan).docx  same text as sent to BI: no price card, no budget, ends at
                                                     "Hasil yang Diterima Bank Indonesia"

Default for every proposal from now on: keep both versions.

usage: python build_final.py <rev4.docx> <out_priced.docx> <out_censored.docx>
"""
import copy
import sys
from pathlib import Path

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

HERE = Path(__file__).resolve().parent
BLUE = RGBColor(0x1C, 0x45, 0x87)

# ---------------------------------------------------------------- text of the Sesi 6-8 pages, copied from the final
SESI = [
    dict(
        title="Sesi 6 : Brand Audit dan Strategi",
        image="narasumber_sesi6.png",
        blocks=[
            ("p", [("Kegiatan ini mengundang ", ""), ("Dicky C. Pelupessy, S.Psi., M.D.S., Ph.D.", "b"),
                   (" sebagai Narasumber Akademisi pada Sesi 6 kegiatan Evaluasi Implementasi Program Edukasi CBP "
                    "Rupiah 2026, sesi Diskusi Tenaga Ahli dengan tema Perumusan Strategi Edukasi CBP Rupiah, yang "
                    "diselenggarakan oleh Departemen Pengelolaan Uang (DPU) Bank Indonesia. Narasumber diharapkan "
                    "membagikan praktik baik, pengalaman, pengetahuan, atau kajian sesuai keahliannya sebagai masukan "
                    "bagi perumusan strategi Program CBP Rupiah ke depannya.", "")]),
            ("p", [("Topik Sesi: ", "b"), ("“Kajian Perilaku, Literasi, dan Edukasi Publik terkait Rupiah”", "b")]),
            ("sub", "Tujuan Sesi"),
            ("ol", [
                [("Peserta memahami determinan perilaku dan literasi masyarakat terkait Rupiah berdasarkan kajian "
                  "ilmiah", "")],
                [("Peserta mengidentifikasi pendekatan edukasi publik dan intervensi perilaku yang berbasis bukti "
                  "untuk Program CBP Rupiah", "")],
                [("Peserta memperoleh landasan konseptual untuk merumuskan tema, pesan kunci, dan segmentasi pada "
                  "sesi berikutnya", "")],
                [("Peserta memahami penelitian terdahulu yang dapat melatarbelakangi penelitian lanjutan terkait "
                  "perilaku, literasi, dan edukasi Rupiah di masyarakat", "")],
            ]),
        ]),
    dict(
        title="Sesi 7: Brand Audit dan Strategi",
        image="narasumber_sesi7.png",
        blocks=[
            ("p", [("Waktu: ", "b"), ("Jumat, 11 Desember 2026", "")]),
            ("p", [("Deskripsi: ", "b"), ("Sesi 7 yang menghadirkan ", ""), ("Danton Sihombing, MFA", "b"),
                   (" (Pakar Branding) menerjemahkan landasan perilaku dari Sesi 6 menjadi kerangka komunikasi yang "
                    "dapat dieksekusi dalam pengelolaan kampanye brand CBP Rupiah. Narasumber membagikan praktik "
                    "terbaik dalam membangun identitas dan arsitektur pesan kampanye (tema besar, pesan kunci, dan "
                    "pesan turunan), menerjemahkan pesan ke bahasa yang konsisten dan mudah dikenali, serta tepat "
                    "berdasarkan pemetaan segmen audiens. Pengalaman membangun merek BUMN, korporasi, dan citra kota "
                    "menjadi rujukan tentang cara menjaga konsistensi pesan antara kantor pusat dan KPwDN sambil "
                    "memberi ruang adaptasi lokal. Hasilnya menjadi masukan bagi diskusi panel.", "")]),
            ("p", [("Pokok Bahasan (dapat disesuaikan oleh Narasumber):", "b")]),
            ("ol", [
                [("Esensi dan kerangka kerja ", ""), ("brand audit", "i"),
                 (": mendiagnosis kesenjangan antara identitas merek dan persepsi publik", "")],
                [("Evaluasi pengalaman dan persepsi publik (", ""), ("brand experience", "i"),
                 (") lintas segmen (anak, pemuda, masyarakat)", "")],
                [("Sekilas tentang Mengolah Temuan Audit ke Strategi Aksi : Menerjemahkan hasil audit menjadi "
                  "rekomendasi perbaikan pesan, penyegaran desain komunikasi, dan peta jalan penguatan ekuitas merek "
                  "jangka panjang.", "")],
                [("Kaitan Brand Audit dengan membangun identitas dan arsitektur pesan kampanye : tema besar, pesan "
                  "kunci, dan pesan turunan.", "")],
            ]),
        ]),
    dict(
        title="Sesi 8: Best Practice Kampanye dan Program Publik Berskala Nasional",
        image="narasumber_sesi8.png",
        blocks=[
            ("p", [("Waktu: ", "b"), ("Jumat, 11 Desember 2026", "")]),
            ("p", [("Deskripsi: ", "b"),
                   ("Sesi ini menghadirkan Ulfa Mahmudah (Kemendikdasmen) yang membagikan praktik baik dari "
                    "kementerian dalam mengelola komunikasi publik dan program berskala nasional dari hulu ke hilir. "
                    "Narasumber membagikan pengalaman di Kemendikdasmen dalam merancang dan menjalankan program "
                    "nasional: mulai dari perumusan kebijakan dan regulasi, desain proses bisnis dan tata kelola, "
                    "koordinasi lintas kementerian/lembaga, hingga pengelolaan pemangku kepentingan pusat–daerah "
                    "dan implementasi di lapangan. Fokus utama adalah pelajaran yang dapat diadopsi Program CBP "
                    "Rupiah: bagaimana menjaga keselarasan pesan dan pelaksanaan antara kantor pusat dan daerah, "
                    "memanfaatkan tata kelola digital, serta memantau dan mengukur hasil program. Sesi ini menjadi "
                    "jembatan praktis sebelum peserta merumuskan strategi edukasi CBP Rupiah kedepannya.", "")]),
            ("p", [("Pokok Bahasan (dapat disesuaikan oleh Narasumber):", "b")]),
            ("ol", [
                [("Manajemen komunikasi publik dari hulu ke hilir: dari kebijakan hingga penerimaan di masyarakat", "")],
                [("Tata kelola dan desain proses bisnis program nasional", "")],
                [("Koordinasi lintas kementerian/lembaga dan manajemen pemangku kepentingan pusat–daerah", "")],
                [("Pemanfaatan tata kelola digital dan sistem untuk implementasi serta pemantauan program", "")],
                [("Pembelajaran implementasi: tantangan di daerah, penyesuaian, dan pengukuran hasil", "")],
            ]),
        ]),
]

# Printed page numbers in the version sent to BI, used as the cached TOC numbers (Word refreshes them on open).
TOC_PAGES = {
    "Profil Teman Journey": 2, "Filosofi Teman Journey": 3, "Nilai Teman Journey": 3, "Perizinan dan Legalitas": 4,
    "Produk dan Layanan": 5, "Rekam Jejak bersama Bank Indonesia": 5, "Layanan yang Dapat Kami Berikan": 7,
    "Cara Kami Mendampingi Bank Indonesia": 8,
    "Evaluasi Implementasi Program Cinta Bangga Paham Rupiah Bank Indonesia 2026": 9, "Latar Belakang": 9,
    "Tujuan dan Sasaran": 10, "Output yang Diharapkan": 10, "Waktu dan Tempat": 11, "Peserta dan Narasumber": 11,
    "Metode Pelaksanaan": 12, "Rincian Agenda per Hari": 13, "Ruang Lingkup Dukungan Teman Journey": 17,
    "Jadwal Kerja": 18, "Hasil yang Diterima Bank Indonesia": 19,
    # priced version only (estimates until Word refreshes the TOC)
    "Tim Pelaksana": 19, "Kerahasiaan Data": 20, "Proposal Anggaran": 21, "Lampiran-lampiran Dokumen": 23,
}
PRICED_ONLY = ("Tim Pelaksana", "Kerahasiaan Data", "Proposal Anggaran", "Lampiran-lampiran Dokumen")


# ---------------------------------------------------------------- helpers
def set_cell(cell, text, par=0):
    """Replace the text of one paragraph in a cell, keeping its first run's formatting."""
    p = cell.paragraphs[par]
    runs = p.runs
    runs[0].text = text
    for r in runs[1:]:
        r._r.getparent().remove(r._r)


def drop_row(table, match):
    rows = [r for r in table.rows if any(match in c.text for c in r.cells)]
    assert len(rows) == 1, (match, len(rows))
    rows[0]._tr.getparent().remove(rows[0]._tr)


def find_table(d, first_cell):
    hits = [t for t in d.tables if t.rows[0].cells[0].text.startswith(first_cell)]
    assert len(hits) == 1, (first_cell, len(hits))
    return hits[0]


def find_table_with(d, header, text):
    hits = [t for t in d.tables if t.rows[0].cells[0].text == header and text in "".join(c.text for r in t.rows for c in r.cells)]
    assert len(hits) == 1, (header, text, len(hits))
    return hits[0]


def par(d, startswith):
    hits = [p for p in d.paragraphs if p.text.startswith(startswith)]
    assert len(hits) == 1, (startswith, len(hits))
    return hits[0]


def new_par(anchor_el, template_p):
    """Empty paragraph after anchor_el carrying template_p's paragraph properties (no runs)."""
    el = copy.deepcopy(template_p._p)
    for child in list(el):
        if child.tag != qn("w:pPr"):
            el.remove(child)
    anchor_el.addnext(el)
    return docx.text.paragraph.Paragraph(el, template_p._parent)


def add_runs(p, runs, size=12):
    for text, fmt in runs:
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(size)
        r.font.color.rgb = BLUE
        r.bold = "b" in fmt or None
        r.italic = "i" in fmt or None


def page_break_before(p):
    ppr = p._p.get_or_add_pPr()
    if ppr.find(qn("w:pageBreakBefore")) is None:
        el = OxmlElement("w:pageBreakBefore")
        ppr.insert(0, el)


def insert_sesi_pages(d):
    jeda = par(d, "Jeda: coffee break 10.15")
    body_t = par(d, "Program Cinta, Bangga, Paham (CBP) Rupiah 2027 perlu")   # justified blue body text
    head_t = par(d, "Tahap 1: survei dan FGD KPwDN")                            # bold blue sub-heading
    anchor = jeda._p
    for s in SESI:
        h = new_par(anchor, head_t)
        add_runs(h, [(s["title"], "b")], size=16)
        page_break_before(h)
        anchor = h._p
        for kind, content in s["blocks"]:
            if kind == "p":
                p = new_par(anchor, body_t)
                p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(4), Pt(6)
                add_runs(p, content, size=11)
                anchor = p._p
            elif kind == "sub":
                p = new_par(anchor, head_t)
                add_runs(p, [(content, "b")])
                anchor = p._p
            else:   # numbered list, written as literal numbers with a hanging indent
                for i, item in enumerate(content, 1):
                    p = new_par(anchor, body_t)
                    pf = p.paragraph_format
                    pf.space_before, pf.space_after = Pt(0), Pt(2)
                    pf.left_indent, pf.first_line_indent = Cm(0.9), Cm(-0.6)
                    pf.tab_stops.add_tab_stop(Cm(0.9))
                    add_runs(p, [(f"{i}.\t", "")] + item)
                    anchor = p._p
        img = new_par(anchor, body_t)
        img.alignment = 1
        img.paragraph_format.space_before = Pt(4)
        img.add_run().add_picture(str(HERE / s["image"]), width=Cm(14.0))
        anchor = img._p
    # the 12 Des agenda starts on a fresh page in the final
    page_break_before(par(d, "Sabtu, 12 Desember 2026: Masukan Bottom-Up"))


def update_toc(d, censored):
    body = d.element.body
    sdt = body.find(qn("w:sdt"))
    for p in list(sdt.iter(qn("w:p"))):
        texts = [t for t in p.iter(qn("w:t"))]
        if not texts:
            continue
        title = "".join(t.text for t in texts[:-1]).strip()
        if title not in TOC_PAGES:
            continue
        if censored and title in PRICED_ONLY:
            p.getparent().remove(p)
            continue
        texts[-1].text = str(TOC_PAGES[title])
    # ask Word to refresh fields (TOC page numbers) when the file is opened
    settings = d.settings.element
    if settings.find(qn("w:updateFields")) is None:
        uf = OxmlElement("w:updateFields")
        uf.set(qn("w:val"), "true")
        settings.append(uf)


def apply_final_edits(d):
    """Every content edit in the version sent to BI, in document order."""
    # Output yang Diharapkan: row 4 contribution reworded, output 5 removed
    t = find_table(d, "No")
    row4 = next(r for r in t.rows if r.cells[0].text.strip() == "4")
    set_cell(row4.cells[2], "Fasilitasi Sesi bersama KPwDN")
    row5 = next(r for r in t.rows if r.cells[0].text.strip() == "5")
    row5._tr.getparent().remove(row5._tr)

    # Waktu dan Tempat: 11 Des is the expert input only, 08.30-15.00
    t = find_table_with(d, "Tanggal", "Masukan top-down")
    r = next(r for r in t.rows if r.cells[0].text.startswith("Jumat"))
    set_cell(r.cells[1], "Masukan top-down: masukan tenaga ahli")
    set_cell(r.cells[2], "08.30-15.00")

    # Narasumber table: Danton's title
    t = find_table(d, "Sesi")
    cell = next(r.cells[2] for r in t.rows if "Danton" in r.cells[2].text)
    i = next(i for i, p in enumerate(cell.paragraphs) if "komunikasi visual" in p.text)
    set_cell(cell, "Tenaga ahli brand strategist", par=i)

    # Metode: "Mulai dari bukti" -> "Mulai dari evidens :"
    p = par(d, "Mulai dari bukti")
    p.runs[0].text = "Mulai dari evidens "

    # Agenda 11 Des: Sesi 9 and 10 removed
    t = find_table_with(d, "Waktu", "Sesi 9:")
    drop_row(t, "Sesi 9:")
    drop_row(t, "Sesi 10:")

    insert_sesi_pages(d)

    # Ruang lingkup card: place and time reworded
    t = find_table(d, "KEGIATAN")
    cell = t.rows[0].cells[2]
    set_cell(cell, "Survei dan FGD daring, dan fasilitasi di tanggal 11 dan 12 Desember, di Hotel Movenpick "
                   "Jimbaran, Bali", par=len(cell.paragraphs) - 1)

    # Jadwal Kerja: 18 and 23 Des rows removed
    t = find_table_with(d, "Tanggal", "18 Des")
    drop_row(t, "18 Des")
    drop_row(t, "23 Des")

    # Hasil yang Diterima: only synthesis report, Output 3 and appendix remain
    t = find_table(d, "Dokumen")
    for m in ("Output 2", "Output 4", "Output 5"):
        drop_row(t, m)
    r = next(r for r in t.rows if "Output 3" in r.cells[0].text)
    set_cell(r.cells[1], "Paparan hasil survei dan FGD untuk KPwDN dengan nilai survei tertinggi dan terendah, dan "
                         "pelajaran yang bisa diterapkan")


def censor(d):
    """Same text as sent to BI: price card emptied (navy box kept), document ends after Hasil yang Diterima."""
    cell = find_table(d, "KEGIATAN").rows[0].cells[4]
    assert "NILAI PENAWARAN" in cell.text
    for p in cell.paragraphs:
        for r in p.runs:
            r._r.getparent().remove(r._r)
    body = d.element.body
    start = par(d, "Tim Pelaksana")._p
    assert start.find(".//" + qn("w:sectPr")) is None
    el = start
    while el is not None and el.tag != qn("w:sectPr"):
        nxt = el.getnext()
        assert el.find(".//" + qn("w:sectPr")) is None, "section break inside the removed tail"
        body.remove(el)
        el = nxt
    body.find(qn("w:sectPr")).addprevious(OxmlElement("w:p"))   # Word needs a paragraph after the last table


def fix_names(d):
    """Team names corrected after rev 4 (Galih 3 Des 2026)."""
    for t in d.tables:
        for row in t.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    for r in p.runs:
                        if "Rizkita Chaerunissa" in r.text:
                            r.text = r.text.replace("Rizkita Chaerunissa", "Rizkitta Amanda")


def keep_captions_with_images(d):
    """Appendix captions sit above their scans; keep each on the same page as its image."""
    for p in d.paragraphs:
        if p.text.strip().startswith(("1.Surat Pernyataan", "2.Nomor Induk", "3. Nomor Pokok")):
            p.paragraph_format.keep_with_next = True


def build(src, out, censored):
    d = docx.Document(src)
    apply_final_edits(d)
    keep_captions_with_images(d)
    fix_names(d)
    if censored:
        censor(d)
    update_toc(d, censored)
    d.core_properties.title = "Proposal Evaluasi Implementasi Program Cinta Bangga Paham Rupiah Bank Indonesia 2026"
    d.save(out)
    print("saved", out)


if __name__ == "__main__":
    src, out_priced, out_censored = sys.argv[1:4]
    build(src, out_priced, censored=False)
    build(src, out_censored, censored=True)
