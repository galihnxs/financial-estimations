"""Revised narasumber SoWs (3 Des 2026) for Sesi 7 (Danton Sihombing) and Sesi 8 (Ulfah Mahmudah).

Text follows their first SoWs (source/SoW_Narasumber Sesi 7 / Sesi 8 ...pdf) with the changes made for Dicky's revised
SoW: the fee now includes local transport (Rp600rb), and the panel line reads "diskusi - tanya jawab". Danton's session
description and topics follow the final proposal sent to BI (Sesi 7: Brand Audit dan Strategi), and his SoW now lists
the message-framework handout he is paid for (RAB line C3). Fees are read from rab_data.PAYOUTS.

usage: python build_sow_narasumber.py danton|ulfah <out.docx>   (one SoW per run)
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import rab_data as R  # noqa: E402
from sow_common import d, para, heading, bullets, table, rupiah, terbilang  # noqa: E402

KEY, OUT = sys.argv[1], sys.argv[2]
PAYEE = {"danton": "Danton Sihombing", "ulfah": "Ulfah Mahmudah"}[KEY]
LINES = {l[0]: l for l in R.LINES}


def payee_total(name):
    total = 0
    for who, code, spec, _tax, _due, _note in R.PAYOUTS:
        if who == name:
            l = LINES[code]
            total += l[8] * l[6] if spec == "unit" else (R.total(l, "cost") if spec == "line" else spec)
    return total


TOTAL = payee_total(PAYEE)

TENTANG_TJ = [
    [("Teman Journey", "b"), (" adalah biro konsultasi pendidikan dan kesejahteraan psikologis, dibawah PT Indo Medika "
     "Resolusi (IMR), yang berkomitmen untuk menciptakan ekosistem pembelajaran yang inklusif, humanis, dan berdampak "
     "sosial. Kami percaya bahwa transformasi pendidikan dimulai dari pemahaman mendalam tentang kebutuhan emosional "
     "dan psikologis peserta didik, pendidik, dan komunitas. Melalui pendekatan integratif yang menggabungkan teori "
     "psikologi kontemporer dengan praktik pendidikan terbaik, Teman Journey memfasilitasi pembangunan komunitas "
     "belajar yang kuat dan berkelanjutan.", "")],
    "Kami memahami bahwa pendidikan bukan hanya tentang transfer pengetahuan, tetapi juga tentang pembentukan "
    "karakter, nilai-nilai, dan keterampilan hidup yang memungkinkan setiap individu menjadi agen perubahan positif "
    "dalam masyarakat.",
]
PENDEKATAN = [
    [("Berbasis data dan bukti: ", "b"), ("setiap rekomendasi didukung oleh data, kajian, atau pengalaman yang dapat "
                                          "dirujuk", "")],
    [("Aplikatif: ", "b"), ("berujung pada rekomendasi konkret yang dapat diterapkan pada Program CBP Rupiah ke "
                            "depannya", "")],
    [("Kontekstual: ", "b"), ("memperhatikan keragaman karakteristik wilayah dan peran KPwDN", "")],
    [("Dialogis: ", "b"), ("memberi ruang tanya jawab dan pertukaran perspektif dengan Tim DPU", "")],
]
TENTANG_KEGIATAN = [
    "Untuk memperkuat dan menstabilkan nilai Rupiah, Bank Indonesia menjalankan kampanye edukasi Cinta, Bangga, Paham "
    "(CBP) Rupiah secara masif di seluruh wilayah sejak 2021, dengan tujuan meningkatkan pemahaman serta mengubah "
    "perilaku masyarakat guna menjaga kualitas uang yang beredar. Penyusunan program perlu terus dilakukan secara "
    "terarah dan berbasis bukti, dengan mempertimbangkan hasil Survei Nasional CBP Rupiah dan Survei Tingkat Kelayakan "
    "Uang Rupiah, perkembangan kebutuhan masyarakat, serta masukan pemangku kepentingan.",
    "Keberhasilan Program CBP Rupiah juga ditentukan oleh efektivitas strategi komunikasi publik serta keselarasan "
    "implementasi antara kantor pusat dan Kantor Perwakilan Bank Indonesia Dalam Negeri (KPwDN). Karena itu, kegiatan "
    "koordinasi dan diskusi melibatkan pakar survei, akademisi, praktisi komunikasi publik, lembaga publik, dan "
    "perwakilan KPwDN. Kegiatan berlangsung pada 10-12 Desember 2026 di Hotel Movenpick Jimbaran, Bali; sesi "
    "Narasumber berada pada hari Jumat, 11 Desember 2026 (Diskusi Tenaga Ahli: Perumusan Strategi Edukasi CBP Rupiah).",
]
TUJUAN_KEGIATAN = [
    "Menggali perspektif akademisi terkait kajian perubahan perilaku masyarakat, literasi, dan edukasi publik",
    "Memahami perspektif pakar komunikasi terkait strategi pesan, kanal, dan segmentasi audiens dalam pengelolaan "
    "kampanye kebijakan publik",
    "Mempelajari praktik baik dari kementerian/lembaga publik mengenai strategi manajemen komunikasi publik dari hulu "
    "ke hilir yang efektif",
]
RUNDOWN = [
    ("Waktu", "Agenda"),
    ("08.30 – 09.00", "Registrasi"),
    ("09.00 – 10.15", "Sesi 6: Kajian perilaku, literasi, dan edukasi publik terkait Rupiah oleh Dicky C. "
                           "Pelupessy, S.Psi., M.D.S., Ph.D. (akademisi)"),
    ("10.15 – 10.30", "Coffee break"),
    ("10.30 – 11.45", "Sesi 7: Strategi pesan, kanal, dan segmentasi audiens oleh Danton Sihombing, MFA (pakar "
                           "komunikasi visual dan branding)"),
    ("11.45 – 13.45", "ISHOMA, termasuk Salat Jumat"),
    ("13.45 – 15.15", "Sesi 8: Best practice kampanye dan program publik berskala nasional oleh Ulfah Mahmudah, "
                           "M.Psi. (Kemendikdasmen)"),
    ("15.15 – 15.30", "Coffee break"),
    ("15.30 – 17.30", "Sesi 9: Diskusi panel - merumuskan tema, pesan kunci, target audiens, dan kanal CBP Rupiah"),
    ("17.30 – 19.30", "ISHOMA"),
    ("19.30 – 21.00", "Sesi 10: Lanjutan diskusi panel"),
]
PRINSIP = [
    [("Humanistik: ", "b"), ("Pembelajaran menghormati otonomi, agency, dan keunikan setiap peserta", "")],
    [("Data Driven: ", "b"), ("apa yang disampaikan berdasarkan data yang empirik.", "")],
    [("Kontekstual: ", "b"), ("Materi dan aktivitas relevan dengan realitas dan kebutuhan peserta", "")],
    [("Partisipatif: ", "b"), ("Peserta adalah co-creators dalam proses pembelajaran, bukan passive recipients", "")],
    [("Teori dan Praktik: ", "b"), ("Keseimbangan antara pemahaman konseptual dan aplikasi praktis", "")],
    [("Reflektif: ", "b"), ("Mendorong peserta untuk merefleksikan pembelajaran dan implikasinya", "")],
    [("Inklusi dan Keadilan: ", "b"), ("Memastikan bahwa semua peserta merasa valued dan memiliki suara.", "")],
]
PAPARAN_ROW = ("Penyusunan Bahan Paparan", "Menyusun dan mengirimkan draf bahan tayang",
               "Draf: 7 Desember 2026\nFinal: 9 Desember 2026")

S = {
    "danton": dict(
        role="Narasumber Pakar Komunikasi Visual dan Branding",
        topic="Strategi Pesan, Kanal, dan Segmentasi Audiens",
        sesi=7,
        name="Danton Sihombing, MFA",
        intro=[("Teman Journey mengundang ", ""), ("Danton Sihombing, MFA", "b"),
               (" (Pakar Komunikasi Visual dan Branding) sebagai Narasumber Pakar Komunikasi Publik pada Sesi 7 kegiatan "
                "Evaluasi Implementasi Program Edukasi CBP Rupiah 2026, sesi Diskusi Tenaga Ahli dengan tema Perumusan "
                "Strategi Edukasi CBP Rupiah, yang diselenggarakan bersama Departemen Pengelolaan Uang (DPU) Bank "
                "Indonesia. Narasumber diharapkan membagikan praktik baik, pengalaman, pengetahuan, atau kajian sesuai "
                "keahliannya sebagai masukan bagi perumusan strategi Program CBP Rupiah ke depannya.", "")],
        tujuan_sesi=[
            "Peserta memahami kerangka penyusunan strategi pesan, identitas kampanye, segmentasi, dan kanal komunikasi "
            "publik",
            "Peserta mengidentifikasi praktik terbaik komunikasi dan branding kampanye kebijakan publik yang relevan "
            "untuk CBP Rupiah",
            "Peserta memperoleh masukan konkret untuk merumuskan tema, pesan kunci, target audiens, dan kanal CBP Rupiah",
        ],
        detail_title="Sesi 7: Brand Audit dan Strategi",
        waktu="Jumat, 11 Desember 2026, 10.30 – 11.45 WITA | Durasi: 75 menit (±45 menit paparan dan ±30 "
              "menit tanya jawab)",
        # description and topics as in the final proposal sent to BI
        deskripsi="Sesi 7 menerjemahkan landasan perilaku dari Sesi 6 menjadi kerangka komunikasi yang dapat "
                  "dieksekusi dalam pengelolaan kampanye brand CBP Rupiah. Narasumber membagikan praktik terbaik dalam "
                  "membangun identitas dan arsitektur pesan kampanye (tema besar, pesan kunci, dan pesan turunan), "
                  "menerjemahkan pesan ke bahasa yang konsisten dan mudah dikenali, serta tepat berdasarkan pemetaan "
                  "segmen audiens. Pengalaman membangun merek BUMN, korporasi, dan citra kota menjadi rujukan tentang "
                  "cara menjaga konsistensi pesan antara kantor pusat dan KPwDN sambil memberi ruang adaptasi lokal. "
                  "Hasilnya menjadi masukan bagi diskusi panel.",
        pokok=[
            [("Esensi dan kerangka kerja ", ""), ("brand audit", "i"),
             (": mendiagnosis kesenjangan antara identitas merek dan persepsi publik", "")],
            [("Evaluasi pengalaman dan persepsi publik (", ""), ("brand experience", "i"),
             (") lintas segmen (anak, pemuda, masyarakat)", "")],
            "Sekilas tentang mengolah temuan audit ke strategi aksi: menerjemahkan hasil audit menjadi rekomendasi "
            "perbaikan pesan, penyegaran desain komunikasi, dan peta jalan penguatan ekuitas merek jangka panjang",
            "Kaitan brand audit dengan membangun identitas dan arsitektur pesan kampanye: tema besar, pesan kunci, dan "
            "pesan turunan",
        ],
        deliverables="1 dokumen bahan tayang, 1 handout contoh kerangka pesan dan identitas visual, 1 catatan "
                     "rekomendasi kunci untuk Program CBP Rupiah (3–5 poin), dan profil singkat/CV untuk pengantar "
                     "moderator",
        metode="Paparan berbasis praktik dan studi kasus kampanye/branding, tanya jawab terfokus.",
        materi="Bahan tayang, contoh kerangka pesan dan identitas visual (handout), contoh materi kampanye",
        scope_extra=[("Penyusunan Handout", "Menyusun contoh kerangka pesan dan identitas visual sebagai handout bagi "
                      "peserta diskusi", "9 Desember 2026")],
        cakupan="penyusunan bahan paparan, penyusunan handout contoh kerangka pesan dan identitas visual, penyampaian "
                "materi sebagai narasumber, dan transportasi lokal",
        profil_extra=None,
        hasil=["Tema dan pesan kunci edukasi CBP Rupiah", "Target audiens dan segmentasinya",
               "Kanal komunikasi yang relevan",
               "Masukan bagi rancangan kegiatan, sasaran, indikator kinerja, serta pembagian peran kantor pusat dan "
               "KPwDN"],
    ),
    "ulfah": dict(
        role="Narasumber Kementerian/Lembaga Publik",
        topic="Best Practice Kampanye dan Program Publik Berskala Nasional",
        sesi=8,
        name="Ulfah Mahmudah, M.Psi.",
        intro=[("Teman Journey mengundang ", ""), ("Ulfah Mahmudah, M.Psi.", "b"),
               (" (Kementerian Pendidikan Dasar dan Menengah (Kemendikdasmen)) sebagai Narasumber Kementerian/Lembaga "
                "Publik pada Sesi 8 kegiatan Evaluasi Implementasi Program Edukasi CBP Rupiah 2026, sesi Diskusi Tenaga "
                "Ahli dengan tema Perumusan Strategi Edukasi CBP Rupiah, yang diselenggarakan bersama Departemen "
                "Pengelolaan Uang (DPU) Bank Indonesia. Narasumber diharapkan membagikan praktik baik, pengalaman, "
                "pengetahuan, atau kajian sesuai keahliannya sebagai masukan bagi perumusan strategi Program CBP Rupiah "
                "ke depannya.", "")],
        tujuan_sesi=[
            "Peserta memahami praktik baik manajemen komunikasi publik dan program berskala nasional dari hulu ke hilir",
            "Peserta mengidentifikasi model tata kelola dan koordinasi pusat–daerah yang dapat diadaptasi untuk CBP "
            "Rupiah",
            "Peserta memperoleh pembelajaran konkret untuk penyusunan indikator kinerja dan pembagian peran kantor "
            "pusat-KPwDN",
        ],
        detail_title="Sesi 8: Best Practice Kampanye dan Program Publik Berskala Nasional",
        waktu="Jumat, 11 Desember 2026, 13.45 – 15.15 WITA",
        deskripsi="Sesi ini menghadirkan praktik baik dari kementerian dalam mengelola komunikasi publik dan program "
                  "berskala nasional dari hulu ke hilir. Narasumber membagikan pengalaman di Kemendikdasmen dalam "
                  "merancang dan menjalankan program nasional: mulai dari perumusan kebijakan dan regulasi, desain "
                  "proses bisnis dan tata kelola, koordinasi lintas kementerian/lembaga, hingga pengelolaan pemangku "
                  "kepentingan pusat–daerah dan implementasi di lapangan. Fokus utama adalah pelajaran yang dapat "
                  "diadopsi Program CBP Rupiah: bagaimana menjaga keselarasan pesan dan pelaksanaan antara kantor pusat "
                  "dan daerah, memanfaatkan tata kelola digital, serta memantau dan mengukur hasil program. Sesi ini "
                  "menjadi jembatan praktis sebelum peserta merumuskan strategi edukasi CBP Rupiah ke depannya.",
        pokok=[
            "Manajemen komunikasi publik dari hulu ke hilir: dari kebijakan hingga penerimaan di masyarakat",
            "Tata kelola dan desain proses bisnis program nasional",
            "Koordinasi lintas kementerian/lembaga dan manajemen pemangku kepentingan pusat–daerah",
            "Pemanfaatan tata kelola digital dan sistem untuk implementasi serta pemantauan program",
            "Pembelajaran implementasi: tantangan di daerah, penyesuaian, dan pengukuran hasil",
        ],
        deliverables="1 dokumen bahan tayang, 1 catatan rekomendasi kunci untuk Program CBP Rupiah (3–5 poin), dan "
                     "profil singkat/CV untuk pengantar moderator",
        metode="Paparan studi kasus berbasis pengalaman kementerian, tanya jawab terfokus",
        materi="Bahan tayang, contoh alur tata kelola program",
        scope_extra=[],
        cakupan="penyusunan bahan paparan, penyampaian materi sebagai narasumber, dan transportasi lokal",
        profil_extra="Banyak peserta berlatar belakang ekonomi dan terbiasa bekerja dengan data, sehingga paparan yang "
                     "didukung data dan bukti akan lebih mudah diterima. Sebagian besar peserta tidak berlatar belakang "
                     "psikologi atau ilmu komunikasi, sehingga konsep perlu disampaikan dengan bahasa yang lugas dan "
                     "contoh yang konkret.",
        hasil=["Masukan bagi rancangan kegiatan, sasaran, indikator kinerja, serta pembagian peran kantor pusat dan "
               "KPwDN"],
    ),
}[KEY]

# ---------------------------------------------------------------- title
for text, size, fmt, after in (("Scope of Work", 18, "b", 2), (S["role"], 13, "b", 0),
                               ("Evaluasi Implementasi Program Edukasi CBP Rupiah 2026", 13, "b", 0),
                               (f"“{S['topic']}”", 13, "bi", 12)):
    para([(text, fmt)], align=1, after=after, size=size)

heading("1. Tentang Teman Journey")
for t in TENTANG_TJ:
    para(t)

heading("2. Tujuan Pekerjaan")
para(S["intro"])
para([("Topik Sesi: ", "b"), (f"“{S['topic']}”", "b")])
heading("Tujuan Sesi", size=12, before=6)
bullets(S["tujuan_sesi"])
heading("Pendekatan Penyampaian", size=12, before=6)
para("Paparan narasumber diharapkan disampaikan dengan pendekatan yang:", after=2)
bullets(PENDEKATAN)

heading("3. Tentang Kegiatan")
for t in TENTANG_KEGIATAN:
    para(t)
heading("Tujuan Kegiatan 11 Desember 2026", size=12, before=6)
bullets(TUJUAN_KEGIATAN)
para([("Metode kegiatan: ", "b"), ("paparan narasumber, tanya jawab seusai setiap paparan, dan diskusi panel untuk "
                                   "merumuskan strategi.", "")])
heading("Rundown Jumat, 11 Desember 2026: Diskusi Tenaga Ahli", size=12, before=6)
table(RUNDOWN, widths=[3.2, 13.3], band="", bold_first_col=False)

heading("Deskripsi Detail Sesi", size=12, before=6)
para([(S["detail_title"], "b")], after=2)
para([("Waktu: ", "b"), (S["waktu"], "")])
para([("Deskripsi: ", "b"), (S["deskripsi"], "")])
para([("Pokok Bahasan (dapat disesuaikan oleh Narasumber):", "b")], after=2)
bullets(S["pokok"])
para([("Deliverables Narasumber: ", "b"), (S["deliverables"], "")])
para([("Metode Penyampaian: ", "b"), (S["metode"], "")])
para([("Materi Pendukung: ", "b"), (S["materi"], "")])

heading("4. Ruang Lingkup Pekerjaan")
table([("Komponen Pekerjaan", "Deskripsi Deliverable", "Tenggat Waktu"), PAPARAN_ROW] + S["scope_extra"] + [
    ("Penyampaian Materi sebagai Narasumber",
     f"Menyampaikan paparan Sesi {S['sesi']} secara luring dan menjawab pertanyaan peserta, serta terlibat dalam diskusi "
     "- tanya jawab", "11 Desember 2026, Hotel Movenpick Jimbaran, Bali")], widths=[4.6, 7.4, 4.5])

heading("5. Biaya & Jadwal Pembayaran")
para([("Total Biaya:", "b")], after=2)
bullets([[(f"{rupiah(TOTAL)},- ({terbilang(TOTAL)} rupiah)", "b"),
          (f" untuk 1 (satu) kegiatan, mencakup {S['cakupan']}.", "")]])
para([("Biaya Perjalanan:", "b")], after=2)
bullets([
    "Tiket perjalanan dan akomodasi narasumber diatur dan ditanggung terpisah oleh penyelenggara, tidak termasuk dalam "
    "honorarium di atas.",
    "Transportasi lokal masuk ke dalam total biaya yang diterima sebagai honorarium.",
])
para([("Jadwal Pembayaran:", "b")], after=2)
bullets(["Tanggal 25 atau paling lambat tanggal 30 pada bulan kegiatan (Desember 2026), setelah sesi terlaksana dan "
         "dokumen administrasi pembayaran diterima"])
para([("Revisi: ", "b"), ("Narasumber bersedia melakukan penyesuaian yang wajar terhadap bahan paparan berdasarkan "
                          "masukan dari Teman Journey, sepanjang masih berada dalam ruang lingkup pekerjaan yang telah "
                          "disepakati.", "")])
para([("Penyelesaian Pekerjaan: ", "b"), ("Pekerjaan dianggap selesai setelah bahan paparan diserahkan, sesi narasumber "
                                          "terlaksana sesuai jadwal, dan catatan rekomendasi pasca-sesi diterima Teman "
                                          "Journey.", "")])
para([("Pajak dan Administrasi: ", "b"), ("Honorarium dikenakan pajak sesuai ketentuan perpajakan yang berlaku di "
                                          "Indonesia. Narasumber menyediakan dokumen administrasi yang diperlukan untuk "
                                          "proses pembayaran (identitas/NPWP dan informasi rekening).", "")])

# ---------------------------------------------------------------- annex
p = heading("Annex 1: Referensi Penyusunan Materi", before=0)
p.paragraph_format.page_break_before = True
para("Agar paparan selaras dengan kebutuhan kegiatan dan nilai-nilai Teman Journey, Narasumber diharapkan meninjau "
     "informasi berikut.")
heading("A. Profil Peserta", size=12, before=6)
bullets(["Tim Departemen Pengelolaan Uang (DPU) Bank Indonesia yang menyusun dan mengelola Program CBP Rupiah",
         "Narasumber lain pada Diskusi Tenaga Ahli (akademisi, pakar komunikasi visual dan branding, dan "
         "kementerian/lembaga) serta Teman Journey sebagai tim pendukung edukasi CBP Rupiah"])
if S["profil_extra"]:
    para(S["profil_extra"])
heading("B. Hasil yang Akan Dirumuskan dari Sesi Ini", size=12, before=6)
para("Paparan Narasumber menjadi bahan bagi diskusi panel untuk merumuskan:", after=2)
bullets(S["hasil"])
heading("C. Prinsip-Prinsip Teman Journey", size=12, before=6)
bullets(PRINSIP)

# ---------------------------------------------------------------- signature
p = heading("Penandatanganan Scope of Work", before=0)
p.paragraph_format.page_break_before = True
para("Dokumen ini menjelaskan tugas, tanggung jawab, deliverable, dan ekspektasi bagi Narasumber. Dengan menandatangani "
     "dokumen ini, kedua belah pihak setuju untuk bekerja sesuai dengan ketentuan yang telah ditetapkan.")
para("")
para("Kamis, 3 Desember 2026", align=0)
t = d.add_table(rows=3, cols=2)
for j, (org, name, title) in enumerate((("Teman Journey", "Rina Erithrina", "Direktur IMR - Teman Journey"),
                                        (S["role"], S["name"], ""))):
    c = t.cell(0, j); c.paragraphs[0].add_run(org).bold = True
    c = t.cell(1, j); c.paragraphs[0].add_run("Tanda Tangan:")
    for _ in range(4):
        c.add_paragraph()
    c = t.cell(2, j); c.paragraphs[0].add_run(name).bold = True
    if title:
        c.add_paragraph(title)

d.core_properties.title = f"Scope of Work {S['role']} - {S['name']} - Evaluasi Implementasi Program Edukasi CBP Rupiah 2026"
d.save(OUT)
print("saved", OUT, "| total", rupiah(TOTAL), "|", terbilang(TOTAL))
