"""Scope of Work for Ribka Lemuel (Strategy Associate), fasilitator pendamping Sesi 7, CBP Rupiah evaluation (4 Des 2026).

Ribka was added after the contract was agreed at Rp150jt (Galih 4 Des 2026) to help Danton Sihombing run Sesi 7 (Brand
Audit dan Strategi). Layout follows the narasumber SoWs (sow_common). Session text follows the final proposal sent to
BI. Fee is her lines in rab_data.PAYOUTS (C5 honor Rp4jt + D4 local transport Rp500rb). Her flight is paid by Teman
Journey (D2, max Rp4jt) and is not part of the fee.

usage: python build_sow_ribka.py <out.docx>
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import rab_data as R  # noqa: E402
from sow_common import d, para, heading, bullets, table, rupiah, terbilang  # noqa: E402

OUT = sys.argv[1]
PAYEE = "Ribka Lemuel"
ROLE = "Fasilitator Pendamping Sesi 7"
LINES = {l[0]: l for l in R.LINES}
FEE_TEXT = {"C5": ("Honorarium fasilitator pendamping", "Persiapan, pendampingan Sesi 7, dan catatan pasca-sesi"),
            "D4": ("Transportasi lokal", "Bandara Ngurah Rai - Hotel Movenpick Jimbaran, pulang-pergi")}


def payout(code):
    for who, c, spec, _tax, _due, _note in R.PAYOUTS:
        if who == PAYEE and c == code:
            l = LINES[c]
            return l[8] * l[6] if spec == "unit" else (R.total(l, "cost") if spec == "line" else spec)
    raise KeyError(code)


FEES = [(FEE_TEXT[c][0], FEE_TEXT[c][1], payout(c)) for c in ("C5", "D4")]
TOTAL = sum(f[2] for f in FEES)
assert TOTAL == sum(payout(c) for c in ("C5", "D4"))

# ---------------------------------------------------------------- title
for text, size, fmt, after in (("Scope of Work", 18, "b", 2), (ROLE, 13, "b", 0),
                               ("Evaluasi Implementasi Program Edukasi CBP Rupiah 2026", 13, "b", 0),
                               ("“Brand Audit dan Strategi”", 13, "bi", 12)):
    para([(text, fmt)], align=1, after=after, size=size)

heading("1. Tentang Teman Journey")
para([("Teman Journey", "b"), (" adalah biro konsultasi pendidikan dan kesejahteraan psikologis, dibawah PT Indo Medika "
      "Resolusi (IMR), yang berkomitmen untuk menciptakan ekosistem pembelajaran yang inklusif, humanis, dan berdampak "
      "sosial. Kami percaya bahwa transformasi pendidikan dimulai dari pemahaman mendalam tentang kebutuhan emosional "
      "dan psikologis peserta didik, pendidik, dan komunitas. Melalui pendekatan integratif yang menggabungkan teori "
      "psikologi kontemporer dengan praktik pendidikan terbaik, Teman Journey memfasilitasi pembangunan komunitas "
      "belajar yang kuat dan berkelanjutan.", "")])
para("Kami memahami bahwa pendidikan bukan hanya tentang transfer pengetahuan, tetapi juga tentang pembentukan "
     "karakter, nilai-nilai, dan keterampilan hidup yang memungkinkan setiap individu menjadi agen perubahan positif "
     "dalam masyarakat.")

heading("2. Tujuan Pekerjaan")
para([("Teman Journey mengundang ", ""), ("Ribka Lemuel", "b"),
      (" (Strategy Associate) sebagai Fasilitator Pendamping pada Sesi 7 kegiatan Evaluasi Implementasi Program Edukasi "
       "CBP Rupiah 2026, sesi Diskusi Tenaga Ahli dengan tema Perumusan Strategi Edukasi CBP Rupiah, yang diselenggarakan "
       "bersama Departemen Pengelolaan Uang (DPU) Bank Indonesia. Fasilitator Pendamping mendampingi narasumber Sesi 7, ",
       ""), ("Danton Sihombing, MFA", "b"),
      (" (Pakar Branding), agar paparan brand audit dan strategi dapat langsung diolah peserta menjadi masukan bagi "
       "perumusan strategi komunikasi Program CBP Rupiah ke depannya.", "")])
para([("Topik Sesi: ", "b"), ("“Brand Audit dan Strategi”", "b")])
heading("Tujuan Penugasan", size=12, before=6)
bullets([
    "Membantu narasumber menyiapkan alur sesi, bahan tayang, dan handout contoh kerangka pesan dan identitas visual, "
    "sehingga selaras dengan temuan survei dan FGD KPwDN",
    "Memandu peserta menerapkan kerangka brand audit pada Program CBP Rupiah dan menjaga tanya jawab tetap terfokus",
    "Merangkum temuan dan masukan peserta dari Sesi 7 menjadi catatan yang siap dipakai Teman Journey dan Tim DPU "
    "dalam merumuskan tema, pesan kunci, dan pesan turunan",
])
heading("Pendekatan Fasilitasi", size=12, before=6)
bullets([
    [("Berbasis data dan bukti: ", "b"), ("diskusi berangkat dari temuan survei dan FGD KPwDN serta paparan "
                                          "narasumber", "")],
    [("Aplikatif: ", "b"), ("berujung pada masukan konkret yang dapat diterapkan pada Program CBP Rupiah ke depannya",
                            "")],
    [("Kontekstual: ", "b"), ("memperhatikan keragaman segmen audiens (anak, pemuda, masyarakat) dan peran KPwDN", "")],
    [("Dialogis: ", "b"), ("memberi ruang tanya jawab dan pertukaran perspektif dengan Tim DPU", "")],
])

heading("3. Tentang Kegiatan")
para("Untuk memperkuat dan menstabilkan nilai Rupiah, Bank Indonesia menjalankan kampanye edukasi Cinta, Bangga, Paham "
     "(CBP) Rupiah secara masif di seluruh wilayah sejak 2021, dengan tujuan meningkatkan pemahaman serta mengubah "
     "perilaku masyarakat guna menjaga kualitas uang yang beredar. Penyusunan program perlu terus dilakukan secara "
     "terarah dan berbasis bukti, dengan mempertimbangkan hasil Survei Nasional CBP Rupiah dan Survei Tingkat Kelayakan "
     "Uang Rupiah, perkembangan kebutuhan masyarakat, serta masukan pemangku kepentingan.")
para("Keberhasilan Program CBP Rupiah juga ditentukan oleh efektivitas strategi komunikasi publik serta keselarasan "
     "implementasi antara kantor pusat dan Kantor Perwakilan Bank Indonesia Dalam Negeri (KPwDN). Sesi yang didampingi "
     "Teman Journey berlangsung di Hotel Movenpick Jimbaran, Bali, pada Jumat, 11 Desember 2026 (masukan top-down dari "
     "tenaga ahli, 08.30-15.00) dan Sabtu, 12 Desember 2026 (masukan bottom-up dari KPwDN). Sesi 7 berada pada hari "
     "Jumat, 11 Desember 2026.")
heading("Rundown Jumat, 11 Desember 2026: Diskusi Tenaga Ahli", size=12, before=6)
table([
    ("Waktu", "Agenda"),
    ("08.30-09.00", "Registrasi"),
    ("09.00-10.15", "Sesi 6: Kajian perilaku, literasi, dan edukasi publik terkait Rupiah oleh Dicky C. Pelupessy, "
                    "S.Psi., M.D.S., Ph.D. (akademisi)"),
    ("10.15-10.30", "Coffee break"),
    ("10.30-11.45", "Sesi 7: Brand audit dan strategi oleh Danton Sihombing, MFA (pakar branding), didampingi Ribka "
                    "Lemuel (fasilitator pendamping)"),
    ("11.45-13.45", "ISHOMA, termasuk Salat Jumat"),
    ("13.45-15.15", "Sesi 8: Best practice kampanye dan program publik berskala nasional oleh Ulfah Mahmudah, M.Psi. "
                    "(Kemendikdasmen)"),
], widths=[3.2, 13.3], band="", bold_first_col=False)

heading("Deskripsi Detail Sesi", size=12, before=6)
para([("Sesi 7: Brand Audit dan Strategi", "b")], after=2)
para([("Waktu: ", "b"), ("Jumat, 11 Desember 2026, 10.30-11.45 WITA", "")])
para([("Deskripsi: ", "b"),
      ("Sesi 7 menerjemahkan landasan perilaku dari Sesi 6 menjadi kerangka komunikasi yang dapat dieksekusi dalam "
       "pengelolaan kampanye brand CBP Rupiah. Narasumber membagikan praktik terbaik dalam membangun identitas dan "
       "arsitektur pesan kampanye (tema besar, pesan kunci, dan pesan turunan), menerjemahkan pesan ke bahasa yang "
       "konsisten dan mudah dikenali, serta tepat berdasarkan pemetaan segmen audiens. Pengalaman membangun merek BUMN, "
       "korporasi, dan citra kota menjadi rujukan tentang cara menjaga konsistensi pesan antara kantor pusat dan KPwDN "
       "sambil memberi ruang adaptasi lokal.", "")])
para([("Pokok Bahasan:", "b")], after=2)
bullets([
    [("Esensi dan kerangka kerja ", ""), ("brand audit", "i"),
     (": mendiagnosis kesenjangan antara identitas merek dan persepsi publik", "")],
    [("Evaluasi pengalaman dan persepsi publik (", ""), ("brand experience", "i"),
     (") lintas segmen (anak, pemuda, masyarakat)", "")],
    "Sekilas tentang mengolah temuan audit ke strategi aksi: menerjemahkan hasil audit menjadi rekomendasi perbaikan "
    "pesan, penyegaran desain komunikasi, dan peta jalan penguatan ekuitas merek jangka panjang",
    "Kaitan brand audit dengan membangun identitas dan arsitektur pesan kampanye: tema besar, pesan kunci, dan pesan "
    "turunan",
])
para([("Deliverables Fasilitator Pendamping: ", "b"),
      ("masukan atas alur sesi, bahan tayang, dan handout; pendampingan Sesi 7 secara luring; dan 1 catatan pasca-sesi "
       "berisi rangkuman temuan brand audit dan masukan peserta (3-5 poin rekomendasi)", "")])

heading("4. Ruang Lingkup Pekerjaan")
table([
    ("Komponen Pekerjaan", "Deskripsi Deliverable", "Tenggat Waktu"),
    ("Persiapan Sesi", "Mengikuti rapat persiapan bersama narasumber dan Teman Journey, memberi masukan atas alur sesi, "
                       "bahan tayang, dan handout contoh kerangka pesan dan identitas visual", "Draf: 7 Desember 2026\n"
                                                                                               "Final: 9 Desember 2026"),
    ("Pendampingan Sesi 7", "Mendampingi narasumber selama sesi secara luring, memandu peserta menerapkan kerangka brand "
                            "audit, dan menjaga tanya jawab tetap terfokus", "11 Desember 2026, Hotel Movenpick "
                                                                             "Jimbaran, Bali"),
    ("Catatan Pasca-Sesi", "Rangkuman temuan brand audit dan masukan peserta (3-5 poin rekomendasi) untuk laporan "
                           "Teman Journey kepada Bank Indonesia", "14 Desember 2026"),
], widths=[4.2, 7.8, 4.5])

heading("5. Biaya & Jadwal Pembayaran")
para([("Total Biaya:", "b")], after=2)
bullets([[(f"{rupiah(TOTAL)},- ({terbilang(TOTAL)} rupiah)", "b"),
          (" untuk 1 (satu) kegiatan, mencakup persiapan sesi, pendampingan Sesi 7, catatan pasca-sesi, dan "
           "transportasi lokal, dengan rincian berikut.", "")]])
table([("Komponen", "Keterangan", "Nilai")] + [(n, k, rupiah(a)) for n, k, a in FEES] + [("TOTAL", "", rupiah(TOTAL))],
      widths=[5.2, 7.8, 3.5], right=(2,))
para([("Biaya Perjalanan:", "b")], after=2)
bullets([
    "Tiket pesawat pulang-pergi Jakarta-Bali diatur dan ditanggung terpisah oleh Teman Journey, tidak termasuk dalam "
    "nilai di atas.",
    "Transportasi lokal di Bali masuk ke dalam total biaya yang diterima Fasilitator Pendamping.",
    "Akomodasi hotel dan konsumsi selama kegiatan disediakan oleh panitia Bank Indonesia di Hotel Movenpick Jimbaran.",
])
para([("Jadwal Pembayaran:", "b")], after=2)
bullets(["Tanggal 25 atau paling lambat tanggal 30 pada bulan kegiatan (Desember 2026), setelah sesi terlaksana, catatan "
         "pasca-sesi diterima, dan dokumen administrasi pembayaran diterima"])
para([("Revisi: ", "b"), ("Fasilitator Pendamping bersedia melakukan penyesuaian yang wajar terhadap catatan pasca-sesi "
                          "berdasarkan masukan dari Teman Journey, sepanjang masih berada dalam ruang lingkup pekerjaan "
                          "yang telah disepakati.", "")])
para([("Penyelesaian Pekerjaan: ", "b"), ("Pekerjaan dianggap selesai setelah Sesi 7 terlaksana sesuai jadwal dan "
                                          "catatan pasca-sesi diterima Teman Journey dalam versi final.", "")])
para([("Kerahasiaan Data: ", "b"), ("Seluruh data dan materi dari Bank Indonesia, termasuk hasil survei KPwDN dan "
                                    "notulensi diskusi, hanya digunakan untuk kegiatan ini dan tidak dibagikan kepada "
                                    "pihak lain.", "")])
para([("Pajak dan Administrasi: ", "b"), ("Honorarium dikenakan pajak sesuai ketentuan perpajakan yang berlaku di "
                                          "Indonesia. Fasilitator Pendamping menyediakan dokumen administrasi yang "
                                          "diperlukan untuk proses pembayaran (identitas/NPWP dan informasi rekening).",
                                          "")])

# ---------------------------------------------------------------- annex
p = heading("Annex 1: Referensi Pelaksanaan", before=0)
p.paragraph_format.page_break_before = True
para("Agar pendampingan selaras dengan kebutuhan kegiatan dan nilai-nilai Teman Journey, Fasilitator Pendamping "
     "diharapkan meninjau informasi berikut.")
heading("A. Profil Peserta", size=12, before=6)
bullets(["Tim Departemen Pengelolaan Uang (DPU) Bank Indonesia yang menyusun dan mengelola Program CBP Rupiah",
         "Narasumber lain pada Diskusi Tenaga Ahli (akademisi, pakar branding, dan kementerian/lembaga) serta Teman "
         "Journey sebagai tim pendukung edukasi CBP Rupiah"])
para("Banyak peserta berlatar belakang ekonomi dan terbiasa bekerja dengan data, sehingga contoh yang didukung data "
     "dan bukti akan lebih mudah diterima. Sebagian besar peserta tidak berlatar belakang ilmu komunikasi atau desain, "
     "sehingga konsep perlu disampaikan dengan bahasa yang lugas dan contoh yang konkret.")
heading("B. Hasil yang Akan Dirumuskan dari Sesi Ini", size=12, before=6)
para("Sesi 7 menjadi bahan bagi Teman Journey dan Tim DPU untuk merumuskan:", after=2)
bullets(["Tema dan pesan kunci edukasi CBP Rupiah", "Target audiens dan segmentasinya", "Kanal komunikasi yang relevan",
         "Masukan bagi rancangan kegiatan, sasaran, indikator kinerja, serta pembagian peran kantor pusat dan KPwDN"])
heading("C. Prinsip-Prinsip Teman Journey", size=12, before=6)
bullets([
    [("Humanistik: ", "b"), ("Pembelajaran menghormati otonomi, agency, dan keunikan setiap peserta", "")],
    [("Data Driven: ", "b"), ("apa yang disampaikan berdasarkan data yang empirik.", "")],
    [("Kontekstual: ", "b"), ("Materi dan aktivitas relevan dengan realitas dan kebutuhan peserta", "")],
    [("Partisipatif: ", "b"), ("Peserta adalah co-creators dalam proses pembelajaran, bukan passive recipients", "")],
    [("Teori dan Praktik: ", "b"), ("Keseimbangan antara pemahaman konseptual dan aplikasi praktis", "")],
    [("Reflektif: ", "b"), ("Mendorong peserta untuk merefleksikan pembelajaran dan implikasinya", "")],
    [("Inklusi dan Keadilan: ", "b"), ("Memastikan bahwa semua peserta merasa valued dan memiliki suara.", "")],
])

# ---------------------------------------------------------------- signature
p = heading("Penandatanganan Scope of Work", before=0)
p.paragraph_format.page_break_before = True
para("Dokumen ini menjelaskan tugas, tanggung jawab, deliverable, dan ekspektasi bagi Fasilitator Pendamping. Dengan "
     "menandatangani dokumen ini, kedua belah pihak setuju untuk bekerja sesuai dengan ketentuan yang telah ditetapkan.")
para("")
para("Jumat, 4 Desember 2026", align=0)
t = d.add_table(rows=3, cols=2)
for j, (org, name, title) in enumerate((("Teman Journey", "Rina Erithrina", "Direktur IMR - Teman Journey"),
                                        (ROLE, PAYEE, "Strategy Associate"))):
    c = t.cell(0, j); c.paragraphs[0].add_run(org).bold = True
    c = t.cell(1, j); c.paragraphs[0].add_run("Tanda Tangan:")
    for _ in range(4):
        c.add_paragraph()
    c = t.cell(2, j); c.paragraphs[0].add_run(name).bold = True
    c.add_paragraph(title)

d.core_properties.title = f"Scope of Work {ROLE} - {PAYEE} - Evaluasi Implementasi Program Edukasi CBP Rupiah 2026"
d.save(OUT)
print("saved", OUT, "| total", rupiah(TOTAL), "|", terbilang(TOTAL))
