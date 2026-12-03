"""Scope of Work for Rizkitta Amanda (internal team, fasilitator), CBP Rupiah evaluation, 1-23 Des 2026.

Structure follows the narasumber SoWs (source/rev.SoW_Narasumber Sesi 6 - Dicky ...pdf): Tentang Teman Journey,
Tujuan Pekerjaan, Tentang Kegiatan, Ruang Lingkup, Biaya & Jadwal Pembayaran, Annex, tanda tangan.
Scope follows the final proposal sent to BI. The fee is her lines in rab_data.PAYOUTS, so the SoW and the team RAB
always agree.

usage: python build_sow_rizkita.py <out.docx>
"""
import sys
from pathlib import Path

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

sys.path.insert(0, str(Path(__file__).resolve().parent))
import rab_data as R  # noqa: E402

HERE = Path(__file__).resolve().parent
LETTERHEAD = HERE / "letterhead_sow.png"
NAME = "Rizkitta Amanda"
ROLE = "Fasilitator"
HEAD = RGBColor(0x2E, 0x55, 0x97)
INK = RGBColor(0x1F, 0x1F, 0x1F)
BODY_FONT, HEAD_FONT = "Cambria", "Calibri"

# ---------------------------------------------------------------- fee, straight from the team RAB
LINES = {l[0]: l for l in R.LINES}
FEE_TEXT = {   # how each RAB line reads in the SoW
    "A2": ("Honorarium fasilitator diskusi", "11 dan 12 Desember 2026"),
    "A3": ("Desain sesi dan alat bantu diskusi", "Persiapan sesi, papan pesan, dan matriks perbandingan KPwDN"),
    "B1": ("Pengolahan dan pelaporan hasil diskusi", "Notulensi, sintesis, dan bagian laporan yang ditugaskan"),
    "D1": ("Uang harian", "10-12 Desember 2026, selama di Bali"),
    "A1": ("Penggantian pulsa", "Komunikasi dan koordinasi selama kegiatan"),
    "D4": ("Transportasi lokal", "Bandara Ngurah Rai - Hotel Movenpick Jimbaran, pulang-pergi"),
}
ORDER = ["A2", "A3", "B1", "D1", "D4", "A1"]


def payout(code):
    for who, c, spec, _tax, due, _note in R.PAYOUTS:
        if who == "Rizkita" and c == code:
            l = LINES[c]
            amt = l[8] * l[6] if spec == "unit" else (R.total(l, "cost") if spec == "line" else spec)
            return amt, due
    raise KeyError(code)


FEES = [(c, *FEE_TEXT[c], *payout(c)) for c in ORDER]
TOTAL = sum(f[3] for f in FEES)
assert TOTAL == sum(payout(c)[0] for c in ORDER)
UPFRONT = sum(f[3] for f in FEES if f[4].startswith("Sebelum"))
LATER = TOTAL - UPFRONT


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

# ---------------------------------------------------------------- content
for text, size, after in (("Scope of Work", 18, 2), (f"{ROLE} Tim Inti Teman Journey", 13, 0),
                          ("Evaluasi Implementasi Program Edukasi CBP Rupiah 2026", 13, 0),
                          ("“Pra-kegiatan, Diskusi Tenaga Ahli, dan Penyelarasan KPwDN”", 13, 12)):
    p = para([(text, "b" if size > 13 or "Evaluasi" in text or "Tim Inti" in text else "bi")], align=1, after=after,
             size=size)

heading("1. Tentang Teman Journey")
para([("Teman Journey", "b"), (" adalah biro konsultasi pendidikan dan kesejahteraan psikologis, dibawah PT Indo "
      "Medika Resolusi (IMR), yang berkomitmen untuk menciptakan ekosistem pembelajaran yang inklusif, humanis, dan "
      "berdampak sosial. Kami percaya bahwa transformasi pendidikan dimulai dari pemahaman mendalam tentang kebutuhan "
      "emosional dan psikologis peserta didik, pendidik, dan komunitas. Melalui pendekatan integratif yang "
      "menggabungkan teori psikologi dengan praktik pendidikan, Teman Journey memfasilitasi pembangunan komunitas "
      "belajar yang kuat dan berkelanjutan.", "")])
para("Kami memahami bahwa pendidikan bukan hanya tentang transfer pengetahuan, tetapi juga tentang pembentukan "
     "karakter, nilai-nilai, dan keterampilan hidup yang memungkinkan setiap individu menjadi agen perubahan positif "
     "dalam masyarakat.")

heading("2. Tujuan Pekerjaan")
para([("Dokumen ini menugaskan ", ""), (NAME, "b"),
      (f" sebagai {ROLE} tim inti Teman Journey pada kegiatan Evaluasi Implementasi Program Edukasi CBP Rupiah 2026 "
       "yang diselenggarakan oleh Departemen Pengelolaan Uang (DPU) Bank Indonesia. Teman Journey mendukung kegiatan "
       "ini dalam tiga tahap: pra-kegiatan (survei 46 KPwDN dan FGD daring), pelaksanaan di Bali pada 11 dan 12 "
       "Desember 2026, dan pelaporan hingga 23 Desember 2026. Fasilitator diharapkan memandu diskusi, menjaga agar "
       "setiap masukan tercatat dalam format yang siap diolah, dan turut menyusun dokumen yang diserahkan kepada Bank "
       "Indonesia.", "")])
heading("Tujuan Penugasan", size=12, before=6)
bullets([
    "Memastikan masukan top-down dari narasumber Diskusi Tenaga Ahli pada 11 Desember tercatat lengkap sebagai bahan "
    "perumusan strategi komunikasi CBP Rupiah",
    "Memandu masukan bottom-up dari KPwDN pada 12 Desember, berangkat dari hasil survei 46 KPwDN dan FGD, sehingga "
    "setiap wilayah, termasuk yang nilai surveinya rendah, ikut bersuara",
    "Mengolah hasil diskusi menjadi dokumentasi praktik baik dan tantangan KPwDN serta lampiran pendukung yang "
    "diserahkan kepada Bank Indonesia",
])
heading("Pendekatan Fasilitasi", size=12, before=6)
bullets([
    [("Mulai dari evidens: ", "b"), ("sesi dibuka dengan ringkasan temuan narasumber atau hasil survei dan FGD KPwDN, "
                                    "supaya rumusan berpijak pada data", "")],
    [("Alat bantu yang terstruktur: ", "b"), ("papan pesan, matriks segmen-kanal, dan matriks perbandingan KPwDN, "
                                              "sehingga hasil langsung tercatat dalam format yang siap diolah", "")],
    [("Semua peserta bersuara: ", "b"), ("kerja kelompok kecil dan pemungutan suara prioritas", "")],
    [("Rangkuman harian: ", "b"), ("setiap akhir hari menyampaikan rangkuman singkat kepada Tim DPU", "")],
])

heading("3. Tentang Kegiatan")
para("Program Cinta, Bangga, Paham (CBP) Rupiah 2027 perlu disusun secara terarah dan berbasis bukti, dengan "
     "mempertimbangkan hasil Survei Nasional CBP Rupiah dan Survei Tingkat Kelayakan Uang Rupiah, perkembangan "
     "kebutuhan masyarakat, serta masukan pemangku kepentingan. Keberhasilan program juga ditentukan oleh efektivitas "
     "strategi komunikasi publik serta keselarasan implementasi antara kantor pusat dan Kantor Perwakilan Bank "
     "Indonesia Dalam Negeri (KPwDN).")
para("Sesi yang didampingi Teman Journey berlangsung di Hotel Movenpick Jimbaran, Bali, pada Jumat, 11 Desember "
     "2026 (masukan top-down dari tenaga ahli, 08.30-15.00) dan Sabtu, 12 Desember 2026 (masukan bottom-up dari "
     "KPwDN, 08.30-17.15). Tim Teman Journey berangkat ke Bali pada 10 Desember 2026.")
heading("Rundown dan Peran Fasilitator", size=12, before=6)
table([
    ("Waktu", "Agenda", "Peran Teman Journey"),
    ("Jumat, 11 Des", "", ""),
    ("08.30-09.00", "Registrasi", "Memastikan narasumber hadir dan bahan tayang siap"),
    ("09.00-10.15", "Sesi 6: Kajian perilaku, literasi, dan edukasi publik terkait rupiah (Dicky C. Pelupessy)",
     "Notulensi"),
    ("10.30-11.45", "Sesi 7: Strategi pesan, kanal, dan segmentasi audiens (Danton Sihombing)", "Notulensi"),
    ("13.45-15.15", "Sesi 8: Praktik baik kampanye dan program publik berskala nasional (Ulfah Mahmudah)",
     "Notulensi"),
    ("Sabtu, 12 Des", "", ""),
    ("08.30-09.00", "Registrasi", "Menyiapkan matriks perbandingan KPwDN dari hasil survei dan FGD"),
    ("09.00-10.30", "Sesi 11: Masukan, tantangan, dan praktik baik pelaksanaan program di KPwDN",
     "Membuka dengan sintesis survei dan FGD, lalu memandu berbagi cerita"),
    ("10.45-12.00", "Sesi 12: Lanjutan masukan, tantangan, dan praktik baik di KPwDN",
     "Lanjutan fasilitasi dan sintesis temuan"),
    ("14.00-15.30", "Sesi 13: Penyempurnaan kegiatan, sasaran, dan indikator kinerja program per wilayah",
     "Memandu kerja kelompok per wilayah"),
    ("15.45-17.15", "Sesi 14: Wrap up, rencana dan tindak lanjut", "Memaparkan rangkuman dua hari"),
], widths=[2.6, 8.0, 5.9], band="")
para([("Pembagian peran per sesi (fasilitator utama, pendamping, notulen) dikonfirmasi oleh fasilitator utama dan "
       "koordinator proyek pada rapat persiapan.", "i")], size=10)

heading("4. Ruang Lingkup Pekerjaan")
table([
    ("Komponen Pekerjaan", "Deskripsi Deliverable", "Tenggat Waktu"),
    ("Pra-kegiatan", "Mendukung FGD daring KPwDN dan laporan sintesis sesuai pembagian tugas dari fasilitator utama",
     "FGD: 3-4 Desember 2026\nSintesis: 9 Desember 2026"),
    ("Persiapan sesi dan alat bantu", "Mengikuti rapat persiapan, menyiapkan papan pesan, matriks segmen-kanal, dan "
     "matriks perbandingan KPwDN", "9 Desember 2026"),
    ("Fasilitasi kegiatan", "Notulensi Sesi 6 sampai 8 (11 Des), memfasilitasi Sesi 11 sampai 14 (12 Des), dan "
     "menyusun rangkuman harian untuk Tim DPU", "11-12 Desember 2026, Hotel Movenpick Jimbaran, Bali"),
    ("Pengolahan dan pelaporan", "Notulensi lengkap, foto hasil alat bantu, dan draf bagian dokumentasi praktik baik "
     "dan tantangan KPwDN (Output 3) yang ditugaskan", "Draf: 18 Desember 2026\nFinal: 21 Desember 2026"),
], widths=[4.2, 7.8, 4.5])

heading("5. Biaya & Jadwal Pembayaran")
para([("Total Biaya:", "b")], after=2)
bullets([[(f"{rupiah(TOTAL)},- ({terbilang(TOTAL)} rupiah)", "b"),
          (" untuk seluruh rangkaian kegiatan (1-23 Desember 2026), dengan rincian berikut. Nilai ini merupakan "
           "jumlah bersih yang diterima Fasilitator.", "")]])
table([("Komponen", "Keterangan", "Nilai")]
      + [(name, note, rupiah(amt)) for _c, name, note, amt, _due in FEES]
      + [("TOTAL", "", rupiah(TOTAL))], widths=[5.2, 7.8, 3.5], right=(2,))
para([("Biaya Perjalanan:", "b")], after=2)
bullets([
    "Tiket pesawat pulang-pergi Jakarta-Bali diatur dan ditanggung terpisah oleh Teman Journey, tidak termasuk dalam "
    "nilai di atas.",
    "Transportasi lokal di Bali masuk ke dalam total biaya yang diterima Fasilitator dan diatur sendiri oleh "
    "Fasilitator.",
    "Akomodasi hotel dan konsumsi selama kegiatan disediakan oleh panitia Bank Indonesia di Hotel Movenpick Jimbaran.",
])
para([("Jadwal Pembayaran:", "b")], after=2)
bullets([
    [("Uang harian dan transportasi lokal ", ""), (rupiah(UPFRONT), "b"), (" dibayarkan sebelum keberangkatan, paling lambat 9 Desember 2026.",
                                                   "")],
    [("Sisa ", ""), (rupiah(LATER), "b"),
     (" dibayarkan setelah laporan akhir diserahkan kepada Bank Indonesia dan pembayaran dari Bank Indonesia diterima "
      "Teman Journey.", "")],
])
para([("Revisi: ", "b"), ("Fasilitator bersedia melakukan penyesuaian yang wajar terhadap notulensi dan draf laporan "
                          "berdasarkan masukan dari fasilitator utama dan Tim DPU, sepanjang masih berada dalam ruang "
                          "lingkup pekerjaan yang telah disepakati.", "")])
para([("Penyelesaian Pekerjaan: ", "b"), ("Pekerjaan dianggap selesai setelah sesi terlaksana sesuai jadwal dan "
                                          "notulensi serta bagian laporan yang ditugaskan diterima oleh fasilitator "
                                          "utama dalam versi final.", "")])
para([("Kerahasiaan Data: ", "b"), ("Seluruh data dan materi dari Bank Indonesia, termasuk hasil survei KPwDN dan "
                                    "notulensi diskusi, hanya digunakan untuk kegiatan ini dan tidak dibagikan kepada "
                                    "pihak lain. Fasilitator bekerja sesuai Kode Etik Psikologi Indonesia (HIMPSI) dan "
                                    "mengelola data pribadi peserta sesuai UU No. 27 Tahun 2022 tentang Pelindungan "
                                    "Data Pribadi.", "")])
para([("Administrasi: ", "b"), ("Fasilitator menyediakan dokumen administrasi yang diperlukan untuk proses pembayaran "
                                "(identitas/NPWP dan informasi rekening).", "")])

# ---------------------------------------------------------------- annex
p = heading("Annex 1: Referensi Pelaksanaan", before=0)
p.paragraph_format.page_break_before = True
para("Agar fasilitasi selaras dengan kebutuhan kegiatan dan nilai-nilai Teman Journey, Fasilitator diharapkan "
     "meninjau informasi berikut.")
heading("A. Profil Peserta", size=12, before=6)
bullets([
    "11 Desember: Tim Departemen Pengelolaan Uang (DPU) Bank Indonesia, akademisi, pakar komunikasi publik, dan "
    "kementerian/lembaga publik",
    "12 Desember: Tim DPU dan KPwDN dengan nilai survei CBP Rupiah tertinggi dan terendah",
])
heading("B. Hasil yang Diterima Bank Indonesia", size=12, before=6)
bullets([
    "Laporan sintesis survei dan FGD KPwDN (Tahap 1, 9 Desember)",
    "Dokumentasi praktik baik dan tantangan KPwDN (Output 3): paparan hasil survei dan FGD untuk KPwDN dengan nilai "
    "survei tertinggi dan terendah, dan pelajaran yang bisa diterapkan",
    "Lampiran: notulensi FGD dan Sesi 6 sampai 14, bahan tayang dan catatan rekomendasi narasumber, foto hasil alat "
    "bantu diskusi",
])
heading("C. Prinsip-Prinsip Teman Journey", size=12, before=6)
bullets([
    [("Humanistik: ", "b"), ("Pembelajaran menghormati otonomi, agency, dan keunikan setiap peserta", "")],
    [("Data Driven: ", "b"), ("apa yang disampaikan berdasarkan data yang empirik", "")],
    [("Kontekstual: ", "b"), ("Materi dan aktivitas relevan dengan realitas dan kebutuhan peserta", "")],
    [("Partisipatif: ", "b"), ("Peserta adalah co-creators dalam proses pembelajaran, bukan passive recipients", "")],
    [("Teori dan Praktik: ", "b"), ("Keseimbangan antara pemahaman konseptual dan aplikasi praktis", "")],
    [("Reflektif: ", "b"), ("Mendorong peserta untuk merefleksikan pembelajaran dan implikasinya", "")],
    [("Inklusi dan Keadilan: ", "b"), ("Memastikan bahwa semua peserta merasa valued dan memiliki suara", "")],
])

# ---------------------------------------------------------------- signature
p = heading("Penandatanganan Scope of Work", before=0)
p.paragraph_format.page_break_before = True
para(f"Dokumen ini menjelaskan tugas, tanggung jawab, deliverable, dan ekspektasi bagi {ROLE}. Dengan menandatangani "
     "dokumen ini, kedua belah pihak setuju untuk bekerja sesuai dengan ketentuan yang telah ditetapkan.")
para("")
para("Kamis, 3 Desember 2026", align=0)
t = d.add_table(rows=3, cols=2)
for j, (org, name, title) in enumerate((("Teman Journey", "Rina Erithrina", "Direktur PT IMR - Teman Journey"),
                                        (ROLE, NAME, "Tim Inti Teman Journey"))):
    c = t.cell(0, j); c.paragraphs[0].add_run(org).bold = True
    c = t.cell(1, j); c.paragraphs[0].add_run("Tanda Tangan:")
    for _ in range(4):
        c.add_paragraph()
    c = t.cell(2, j); c.paragraphs[0].add_run(name).bold = True; c.add_paragraph(title)

d.core_properties.title = f"Scope of Work {ROLE} - {NAME} - Evaluasi Implementasi Program Edukasi CBP Rupiah 2026"
d.save(sys.argv[1])
print("saved", sys.argv[1], "| total", rupiah(TOTAL), "| upfront", rupiah(UPFRONT), "| later", rupiah(LATER))
print("terbilang:", terbilang(TOTAL))
