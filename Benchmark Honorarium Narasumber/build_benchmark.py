from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
import sys

OUT = sys.argv[1]
wb = Workbook()

NAVY = "1F3A5F"
HDR = PatternFill("solid", fgColor=NAVY)
SEC = PatternFill("solid", fgColor="DCE6F1")
INP = PatternFill("solid", fgColor="FFF2CC")
thin = Side(style="thin", color="BFBFBF")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
WHITE = Font(bold=True, color="FFFFFF")
RP = '"Rp"#,##0'
USD = '"$"#,##0'


def title(ws, text, sub):
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=14, color=NAVY)
    ws["A2"] = sub
    ws["A2"].font = Font(italic=True, size=9, color="595959")


def header(ws, row, cols):
    for i, c in enumerate(cols, 1):
        cell = ws.cell(row=row, column=i, value=c)
        cell.fill = HDR
        cell.font = WHITE
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        cell.border = BOX


def widths(ws, ws_widths):
    for col, w in ws_widths.items():
        ws.column_dimensions[col].width = w


# ---------------- Sheet 1: Pagu ----------------
ws = wb.active
ws.title = "1. Pagu Honorarium"
title(ws, "Benchmark Pagu Honorarium Narasumber, Moderator, Pengajar & Tenaga Ahli (APBN)",
      "Dasar angka: PMK 32/2025 tentang SBM TA 2026. Untuk TA 2027 berlaku PMK 54/2026, yang besarannya ditetapkan terpisah oleh Menkeu (lihat sheet 4).")
cols = ["No", "Kategori", "Jabatan / Peran", "Satuan", "Pagu (Rp)", "Sifat SBM", "Keterangan / Batasan", "Rujukan (PMK 32/2025)"]
header(ws, 4, cols)

BT = "Batas tertinggi"
DL = "Dapat dilampaui"
rows = [
    ("A. NARASUMBER PEJABAT NEGARA / ASN / TNI / POLRI (seminar, rapat, sosialisasi, bimtek, workshop, FGD, sejenis)",),
    ("Narasumber Pemerintah", "Menteri / Pejabat setingkat Menteri / Pejabat Negara lainnya / Wakil Menteri / yang disetarakan", "OJ (orang/jam)", 1700000, BT, "1 jam = 60 menit, panel maupun individual. Narasumber dari luar K/L & luar BA penyelenggara (atau dosen PTN Kemendikti/Kemenag di luar satker). Tidak untuk diklat.", "Lamp. I, 9.1.a"),
    ("Narasumber Pemerintah", "Pejabat Eselon I / yang disetarakan", "OJ", 1400000, BT, "Idem", "Lamp. I, 9.1.b"),
    ("Narasumber Pemerintah", "Pejabat Eselon II / yang disetarakan", "OJ", 1000000, BT, "Idem", "Lamp. I, 9.1.c"),
    ("Narasumber Pemerintah", "Pejabat Eselon III ke bawah / yang disetarakan (termasuk staf/fungsional)", "OJ", 900000, BT, "Idem", "Lamp. I, 9.1.d"),
    ("B. NARASUMBER NON-PEMERINTAH: PAKAR / PRAKTISI / PROFESIONAL (tenaga ahli dari luar K/L penyelenggara)",),
    ("Pakar/Praktisi/Profesional", "Kegiatan di dalam negeri", "OJ", 1700000, DL, "Boleh melebihi pagu dengan mempertimbangkan harga pasar serta prinsip ekonomis, efisien, efektif. Berlaku juga untuk diklat. Online wajib live (bukan rekaman).", "Lamp. II, 8.1"),
    ("Pakar/Praktisi/Profesional", "Kegiatan di luar negeri: Kelas A (setara Menteri, ketua/wakil ketua lembaga negara)", "OH (orang/hari)", None, DL, "USD 330 per orang per hari", "Lamp. II, 8.2.a"),
    ("Pakar/Praktisi/Profesional", "Kegiatan di luar negeri: Kelas B (setara Dubes, PNS IV/c ke atas, Pati TNI/POLRI, anggota lembaga negara)", "OH", None, DL, "USD 275 per orang per hari", "Lamp. II, 8.2.b"),
    ("Pakar/Praktisi/Profesional", "Kegiatan di luar negeri: Kelas C (setara PNS III/c s.d. IV/b, Pamen TNI/POLRI)", "OH", None, DL, "USD 220 per orang per hari", "Lamp. II, 8.2.c"),
    ("C. MODERATOR, PEMBAWA ACARA, PANITIA",),
    ("Pendukung Acara", "Moderator (ASN/TNI/POLRI)", "Orang/kali", 700000, BT, "Dari luar K/L & BA penyelenggara. Tidak untuk diklat/pelatihan.", "Lamp. I, 9.2"),
    ("Pendukung Acara", "Pembawa Acara (MC)", "OK (orang/kegiatan)", 400000, BT, "Hanya bila acara dihadiri Menteri/setingkat, peserta min. 300 orang, lintas K/L/pihak lain.", "Lamp. I, 9.3"),
    ("Pendukung Acara", "Panitia: Penanggung Jawab", "OK", 450000, BT, "Peserta sasaran dari luar K/L, luring. Jumlah panitia berhonor maks. 10% peserta luring; bila peserta < 40 orang, maks. 4 orang.", "Lamp. I, 9.4.a"),
    ("Pendukung Acara", "Panitia: Ketua / Wakil Ketua", "OK", 400000, BT, "Idem", "Lamp. I, 9.4.b"),
    ("Pendukung Acara", "Panitia: Sekretaris", "OK", 300000, BT, "Idem", "Lamp. I, 9.4.c"),
    ("Pendukung Acara", "Panitia: Anggota (termasuk panitia non-ASN tambahan)", "OK", 300000, BT, "Idem", "Lamp. I, 9.4.d"),
    ("D. DIKLAT / PELATIHAN (JP = 45 menit)",),
    ("Diklat", "Penceramah (Pejabat Eselon II ke atas/setara, dari luar unit K/L penyelenggara)", "OJP (orang/jam pelajaran)", 1000000, BT, "Untuk wawasan/sharing experience kepada peserta diklat.", "Lamp. I, 21.1"),
    ("Diklat", "Pengajar dari luar satker penyelenggara", "OJP", 300000, BT, "Hanya bila kebutuhan pengajar tidak terpenuhi dari satker penyelenggara.", "Lamp. I, 21.2"),
    ("Diklat", "Pengajar dari dalam satker penyelenggara (widyaiswara/pegawai)", "OJP", 200000, BT, "Widyaiswara: hanya atas kelebihan jam tatap muka minimal.", "Lamp. I, 21.3"),
    ("Diklat", "Penyusunan Modul Diklat", "Per modul", 5000000, BT, "Modul baru atau penyempurnaan min. 50% substansi.", "Lamp. I, 21.4"),
    ("Diklat", "Panitia diklat s.d. 5 hari: PJ / Ketua / Sekretaris / Anggota", "OK", 450000, BT, "PJ Rp450rb; Ketua/Waket Rp400rb; Sekretaris & Anggota Rp300rb. Maks. 10% peserta (min. peserta < 40 → maks. 4 orang).", "Lamp. I, 21.5.a"),
    ("Diklat", "Panitia diklat 6 s.d. 30 hari: PJ / Ketua / Sekretaris / Anggota", "OK", 675000, BT, "PJ Rp675rb; Ketua/Waket Rp600rb; Sekretaris & Anggota Rp450rb.", "Lamp. I, 21.5.b"),
    ("Diklat", "Panitia diklat > 30 hari: PJ / Ketua / Sekretaris / Anggota", "OK", 900000, BT, "PJ Rp900rb; Ketua/Waket Rp800rb; Sekretaris & Anggota Rp600rb.", "Lamp. I, 21.5.c"),
    ("E. PERGURUAN TINGGI",),
    ("Pendidikan Tinggi", "Mengajar Dosen Tamu: Nasional", "OJ", 500000, BT, "", "Lamp. I, 11.3.6.a"),
    ("Pendidikan Tinggi", "Mengajar Dosen Tamu: Internasional", "OJ", 850000, BT, "", "Lamp. I, 11.3.6.b"),
    ("F. TENAGA AHLI / SAKSI AHLI / TIM",),
    ("Tenaga Ahli", "Pemberi Keterangan Ahli/Saksi Ahli: Menteri/Pejabat Negara/Wamen/Eselon I/setara", "Orang/kali", 5600000, BT, "Untuk penyidikan/persidangan. Saksi ahli pakar/praktisi/profesional non-ASN: mengacu harga pasar.", "Lamp. I, 10.1.a"),
    ("Tenaga Ahli", "Pemberi Keterangan Ahli/Saksi Ahli: Eselon II ke bawah/setara", "Orang/kali", 4000000, BT, "Idem", "Lamp. I, 10.1.b"),
    ("Tenaga Ahli", "Honorarium Beracara (mewakili instansi di pengadilan)", "Orang/kali", 1800000, BT, "Tugas tambahan, tidak duplikasi dengan gaji/tukin.", "Lamp. I, 10.2"),
    ("Tim Pelaksana", "Tim Pelaksana Kegiatan (SK Presiden): Pengarah s.d. Anggota", "OB (orang/bulan)", 2500000, BT, "Pengarah 2,5jt; PJ 2,25jt; Ketua 2jt; Waket 1,75jt; Sekretaris & Anggota 1,5jt.", "Lamp. I, 16.1.1"),
    ("Tim Pelaksana", "Tim Pelaksana Kegiatan (SK Menteri): Pengarah s.d. Anggota", "OB", 1500000, BT, "Pengarah 1,5jt; PJ 1,25jt; Ketua 1jt; Waket 850rb; Sekretaris & Anggota 750rb.", "Lamp. I, 16.1.2"),
    ("Tim Pelaksana", "Tim Pelaksana Kegiatan (SK Eselon I): Pengarah s.d. Anggota", "OB", 750000, BT, "Pengarah 750rb; PJ 700rb; Ketua 650rb; Waket 600rb; Sekretaris & Anggota 500rb.", "Lamp. I, 16.1.3"),
    ("Tim Pelaksana", "Tim Pelaksana Kegiatan (SK KPA): Pengarah s.d. Anggota", "OB", 500000, BT, "Pengarah 500rb; PJ 450rb; Ketua 400rb; Waket 350rb; Sekretaris & Anggota 300rb.", "Lamp. I, 16.1.4"),
    ("G. LAINNYA",),
    ("Lainnya", "Rohaniwan (pengambilan sumpah jabatan)", "OK", 400000, BT, "", "Lamp. I, 15"),
    ("Lainnya", "Penyuluh Non-ASN: SLTA / Sarjana Muda / Sarjana / S2", "OB", 2800000, BT, "SLTA 2,1jt; Sarjana Muda 2,4jt; Sarjana 2,6jt; S2 2,8jt (angka di kolom = tertinggi).", "Lamp. I, 13"),
]

usd = {"Lamp. II, 8.2.a": 330, "Lamp. II, 8.2.b": 275, "Lamp. II, 8.2.c": 220}
r = 5
n = 0
for row in rows:
    if len(row) == 1:
        ws.cell(row=r, column=1, value=row[0]).font = Font(bold=True, color=NAVY)
        for c in range(1, 9):
            ws.cell(row=r, column=c).fill = SEC
            ws.cell(row=r, column=c).border = BOX
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
    else:
        n += 1
        vals = [n] + list(row)
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.border = BOX
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        pc = ws.cell(row=r, column=5)
        if row[6] in usd:
            pc.value = usd[row[6]]
            pc.number_format = USD
        else:
            pc.number_format = RP
        pc.font = Font(bold=True)
        if row[4] == DL:
            ws.cell(row=r, column=6).font = Font(bold=True, color="C00000")
    r += 1

ws.cell(row=r + 1, column=1, value="Singkatan: OJ = orang/jam (60 menit); OJP = orang/jam pelajaran (45 menit); OK = orang/kegiatan; OH = orang/hari; OB = orang/bulan.").font = Font(italic=True, size=9)
ws.cell(row=r + 2, column=1, value="Untuk baris tim/panitia yang memuat beberapa peran, kolom Pagu menampilkan angka tertinggi; rincian per peran ada di kolom Keterangan.").font = Font(italic=True, size=9)
widths(ws, {"A": 5, "B": 22, "C": 48, "D": 16, "E": 14, "F": 15, "G": 60, "H": 18})
ws.freeze_panes = "A5"

# ---------------- Sheet 2: Ketentuan ----------------
k = wb.create_sheet("2. Ketentuan Penting")
title(k, "Ketentuan & Batasan Pemberian Honorarium", "Ringkasan aturan pakai dari PMK 32/2025 (SBM TA 2026) dan PMK 54/2026 (SBM TA 2027).")
header(k, 4, ["No", "Topik", "Ketentuan", "Implikasi praktis"])
rules = [
    ("Sifat SBM", "SBM 'batas tertinggi' tidak boleh dilampaui. SBM 'dapat dilampaui' boleh lebih tinggi dengan pertimbangan harga pasar dan prinsip ekonomis, efisien, efektif (PMK 54/2026 Pasal 2).", "Narasumber pemerintah = plafon keras. Pakar/praktisi/profesional (non-pemerintah) = boleh di atas Rp1,7jt/jam bila ada justifikasi harga pasar (simpan bukti: invoice sebelumnya, rate card, CV)."),
    ("Siapa 'narasumber pemerintah'", "Honorarium Narasumber (Lamp. I 9.1) diberikan kepada Pejabat Negara/ASN/TNI/POLRI.", "Narasumber non-ASN (psikolog praktik, akademisi PTS, konsultan, praktisi) masuk kategori Pakar/Praktisi/Profesional, bukan tabel eselon."),
    ("Asal narasumber", "Harus dari luar K/L dan luar Bagian Anggaran (BA) penyelenggara, atau dosen PTN (Kemendikti/Kemenag) di luar satker penyelenggara. Hanya satker penyelenggara yang membayar.", "ASN internal penyelenggara tidak bisa dibayar sebagai narasumber di acaranya sendiri."),
    ("Satuan jam", "1 jam narasumber = 60 menit (panel maupun individual). 1 JP diklat = 45 menit.", "Sesi 90 menit = 1,5 jam narasumber, atau 2 JP diklat."),
    ("Diklat vs non-diklat", "Honor narasumber & moderator (Lamp. I 9.1–9.2) tidak berlaku untuk diklat/pelatihan; diklat memakai Penceramah/Pengajar per JP (Lamp. I 21). Pakar/praktisi/profesional boleh di diklat.", "Untuk pelatihan, ASN dibayar sebagai pengajar (Rp300rb/JP dari luar satker) atau penceramah (Rp1jt/JP khusus Eselon II ke atas)."),
    ("Online", "Daring hanya bila live melalui aplikasi, bukan rekaman/hasil taping.", "Video rekaman tidak bisa dibayar honor narasumber."),
    ("Pembawa acara", "Hanya bila dihadiri Menteri/setingkat, peserta min. 300 orang, lintas K/L/pihak lain.", "Acara kecil: MC tidak dapat honor dari SBM."),
    ("Jumlah panitia berhonor", "Maks. 10% dari peserta luring; bila peserta < 40 orang maks. 4 orang. Peserta sasaran harus dari luar K/L.", "Batasi struktur panitia di RAB."),
    ("Narasumber luar negeri", "Pakar/praktisi/profesional untuk kegiatan di luar negeri dikelompokkan Kelas A/B/C (USD 330/275/220 per hari) berdasarkan penyetaraan jabatan/golongan.", ""),
    ("Batas jam per hari", "PMK SBM tidak mengatur batas jam per hari. Sebagian instansi (mis. SBM internal universitas) membatasi maks. 4 jam/hari/narasumber.", "Cek SBM/SBK internal instansi pemberi kerja; aturan internal bisa lebih ketat dari PMK."),
    ("Instansi daerah (APBD)", "APBD tidak memakai PMK SBM, melainkan Perpres Standar Harga Satuan Regional dan SSH/Perkada masing-masing daerah.", "Untuk klien Pemda, minta SSH/Pergub/Perbup/Perwal yang berlaku."),
    ("PPh 21 — ASN (dari APBN/APBD)", "Honor bagi PNS/TNI/POLRI dikenai PPh 21 final (PP 80/2010): Gol. I & II 0%, Gol. III 5%, Gol. IV 15%.", "Pagu SBM adalah bruto; neto yang diterima = pagu − PPh."),
    ("PPh 21 — Non-ASN (bukan pegawai)", "PPh 21 = tarif Pasal 17 × 50% penghasilan bruto (PMK 168/2023). Lapisan pertama 5% → efektif ±2,5% dari bruto.", "Efektif bisa lebih tinggi bila penghasilan kumulatif dari pemberi kerja yang sama melewati lapisan tarif berikutnya."),
]
for i, (t, kt, im) in enumerate(rules, 1):
    for c, v in enumerate([i, t, kt, im], 1):
        cell = k.cell(row=4 + i, column=c, value=v)
        cell.border = BOX
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    k.cell(row=4 + i, column=2).font = Font(bold=True)
widths(k, {"A": 5, "B": 26, "C": 70, "D": 60})

# ---------------- Sheet 3: Kalkulator ----------------
c = wb.create_sheet("3. Kalkulator")
title(c, "Kalkulator Pagu Honorarium per Narasumber", "Isi sel kuning. Pagu mengacu sheet '1. Pagu Honorarium'. Tarif usulan dibandingkan dengan pagu.")
# lookup table
lk = [
    ("Menteri/setingkat (OJ)", 1700000, "Batas tertinggi"),
    ("Eselon I/setara (OJ)", 1400000, "Batas tertinggi"),
    ("Eselon II/setara (OJ)", 1000000, "Batas tertinggi"),
    ("Eselon III ke bawah/setara (OJ)", 900000, "Batas tertinggi"),
    ("Pakar/Praktisi/Profesional DN (OJ)", 1700000, "Dapat dilampaui"),
    ("Moderator (per kali)", 700000, "Batas tertinggi"),
    ("Penceramah Diklat Es. II+ (OJP)", 1000000, "Batas tertinggi"),
    ("Pengajar Diklat luar satker (OJP)", 300000, "Batas tertinggi"),
    ("Pengajar Diklat dalam satker (OJP)", 200000, "Batas tertinggi"),
    ("Dosen Tamu Nasional (OJ)", 500000, "Batas tertinggi"),
]
c["J4"] = "Tabel acuan"
c["J4"].font = Font(bold=True)
header_cells = ["Kategori", "Pagu/satuan", "Sifat"]
for i, h in enumerate(header_cells):
    cell = c.cell(row=5, column=10 + i, value=h)
    cell.fill = HDR; cell.font = WHITE; cell.border = BOX
for i, (a, b, s) in enumerate(lk):
    c.cell(row=6 + i, column=10, value=a).border = BOX
    cb = c.cell(row=6 + i, column=11, value=b); cb.number_format = RP; cb.border = BOX
    c.cell(row=6 + i, column=12, value=s).border = BOX
last = 5 + len(lk)

cols = ["No", "Nama Narasumber", "Kategori", "Jumlah jam/JP/kali", "Pagu per satuan", "Total pagu", "Tarif usulan per satuan", "Total usulan", "Status vs pagu"]
header(c, 4, cols)
dv = DataValidation(type="list", formula1=f"=$J$6:$J${last}", allow_blank=True)
c.add_data_validation(dv)
examples = [("Contoh: Narasumber Kemendikdasmen (Eselon II)", "Eselon II/setara (OJ)", 2, None),
            ("Contoh: Psikolog praktisi", "Pakar/Praktisi/Profesional DN (OJ)", 3, 2000000)]
for i in range(15):
    rr = 5 + i
    c.cell(row=rr, column=1, value=i + 1)
    if i < len(examples):
        nm, kat, jm, tu = examples[i]
        c.cell(row=rr, column=2, value=nm)
        c.cell(row=rr, column=3, value=kat)
        c.cell(row=rr, column=4, value=jm)
        c.cell(row=rr, column=7, value=tu)
    dv.add(c.cell(row=rr, column=3))
    for col in (2, 3, 4, 7):
        c.cell(row=rr, column=col).fill = INP
    c.cell(row=rr, column=5, value=f'=IF(C{rr}="","",VLOOKUP(C{rr},$J$6:$L${last},2,FALSE))')
    c.cell(row=rr, column=6, value=f'=IF(OR(C{rr}="",D{rr}=""),"",D{rr}*E{rr})')
    c.cell(row=rr, column=8, value=f'=IF(OR(G{rr}="",D{rr}=""),"",D{rr}*G{rr})')
    c.cell(row=rr, column=9, value=(f'=IF(OR(C{rr}="",G{rr}=""),"",IF(G{rr}<=E{rr},"Sesuai pagu",'
                                    f'IF(VLOOKUP(C{rr},$J$6:$L${last},3,FALSE)="Dapat dilampaui",'
                                    f'"Di atas SBM - perlu justifikasi harga pasar","MELEBIHI PAGU - tidak boleh")))'))
    for col in (5, 6, 7, 8):
        c.cell(row=rr, column=col).number_format = RP
    for col in range(1, 10):
        c.cell(row=rr, column=col).border = BOX
tr = 20
c.cell(row=tr, column=2, value="TOTAL").font = Font(bold=True)
c.cell(row=tr, column=6, value="=SUM(F5:F19)").number_format = RP
c.cell(row=tr, column=8, value="=SUM(H5:H19)").number_format = RP
c.cell(row=tr, column=6).font = Font(bold=True)
c.cell(row=tr, column=8).font = Font(bold=True)
c.cell(row=22, column=2, value="Catatan: angka adalah bruto (sebelum PPh 21). Baris contoh boleh dihapus/ditimpa.").font = Font(italic=True, size=9)
widths(c, {"A": 5, "B": 40, "C": 34, "D": 12, "E": 15, "F": 15, "G": 16, "H": 15, "I": 38, "J": 34, "K": 14, "L": 16})

# ---------------- Sheet 4: Sumber ----------------
s = wb.create_sheet("4. Dasar Hukum & Status")
title(s, "Dasar Hukum, Status Berlaku & Catatan Verifikasi", "Disusun 30 Nov 2026.")
header(s, 4, ["Regulasi", "Isi", "Status", "Tautan"])
src = [
    ("PMK 32/2025 tentang SBM TA 2026", "Memuat besaran lengkap semua satuan biaya honorarium (sumber angka di file ini).", "Berlaku untuk pelaksanaan anggaran TA 2026.", "https://jdih.kemenkeu.go.id/api/download/ccce2e9f-11fe-41ee-9da3-c7d42609b484/2025pmkeuangan032.pdf"),
    ("PMK 54/2026 tentang Standar Biaya Masukan", "Ditetapkan 22 Juli 2026, diundangkan/berlaku 31 Juli 2026. Dipakai menyusun RKA mulai TA 2027. Hanya memuat jenis & penjelasan satuan biaya; rincian besaran ditetapkan oleh Menteri Keuangan (Pasal 3 ayat 3).", "Berlaku. Kategori honorarium narasumber/moderator/MC/panitia tetap batas tertinggi; Narasumber Pakar/Praktisi/Profesional tetap dapat dilampaui.", "https://jdih.kemenkeu.go.id/dok/pmk-54-tahun-2026/summary"),
    ("Penetapan besaran SBM TA 2027 (oleh Menkeu)", "Dokumen besaran nominal TA 2027.", "BELUM DITEMUKAN di JDIH saat penyusunan. Angka TA 2027 perlu dikonfirmasi; gunakan angka TA 2026 sebagai acuan sementara.", ""),
    ("PP 80/2010", "Tarif PPh 21 final atas honorarium bagi PNS/TNI/POLRI yang dibebankan ke APBN/APBD.", "Berlaku.", ""),
    ("PMK 168/2023", "Petunjuk pelaksanaan PPh 21 (termasuk bukan pegawai: 50% bruto × tarif Pasal 17).", "Berlaku.", ""),
    ("SSH / Perkada daerah", "Standar harga untuk kegiatan APBD (Pemprov/Pemkab/Pemkot).", "Bervariasi per daerah.", ""),
]
for i, row in enumerate(src, 1):
    for cc, v in enumerate(row, 1):
        cell = s.cell(row=4 + i, column=cc, value=v)
        cell.border = BOX
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    s.cell(row=4 + i, column=1).font = Font(bold=True)
s.cell(row=4 + 3, column=3).font = Font(bold=True, color="C00000")
widths(s, {"A": 32, "B": 60, "C": 50, "D": 50})

for sh in wb.worksheets:
    sh.sheet_view.showGridLines = False
    sh.page_setup.orientation = "landscape"
    sh.page_setup.fitToWidth = 1
wb.save(OUT)
print("saved", OUT)
