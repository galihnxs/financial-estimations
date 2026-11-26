"""Excel model for the 2027 forecast (Bahasa Indonesia). Reads ../deck/forecast_2027.json from forecast_2027.py.
Run: python -I build_forecast_xlsx.py  ->  ../deck/TJ_Proyeksi_2027.xlsx
The 'Proyeksi' sheet is the point model in formulas (edit the blue cells on 'Asumsi' and 'Rencana_Bulanan').
The 'Simulasi' sheet holds the P10/P50/P90 bands from the Python Monte Carlo as values."""
import json, pathlib
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L

ROOT = pathlib.Path(__file__).resolve().parents[1]
J = json.loads((ROOT / "deck" / "forecast_2027.json").read_text())
OUT = ROOT / "deck" / "TJ_Proyeksi_2027.xlsx"
P, I, R = J["plan"], J["inputs"], J["result"]
MON = J["months"]
TOPIC_ID = {"Parenting & child": "Anak & orang tua", "Work stress & burnout": "Burnout & stres kerja",
            "Career & study direction": "Karier & jurusan", "Self-worth & emotions": "Harga diri & emosi",
            "Psychologist & service intro": "Kenalan psikolog & layanan", "Events & media": "Acara & media",
            "Love & relationships": "Cinta & hubungan", "B2B & institutions": "B2B & institusi",
            "Hiring & volunteer": "Rekrutmen", "Other": "Lainnya"}

F = "Arial"
f_base, f_in, f_link, f_bold = Font(name=F, size=10), Font(name=F, size=10, color="0000FF"), Font(name=F, size=10, color="008000"), Font(name=F, size=10, bold=True)
f_h1, f_h2, f_note = Font(name=F, size=14, bold=True, color="542115"), Font(name=F, size=11, bold=True, color="542115"), Font(name=F, size=9, italic=True, color="6B5A50")
YEL = PatternFill("solid", fgColor="FFFF00"); HEAD = PatternFill("solid", fgColor="E8D4AC"); BAND = PatternFill("solid", fgColor="F6EFE2")
thin = Border(bottom=Side(style="thin", color="C9B78D"))
RP, PCT, NUM1, NUM0, X2 = '#,##0;(#,##0);"-"', '0.0%;(0.0%);"-"', '#,##0.0;(#,##0.0);"-"', '#,##0;(#,##0);"-"', '0.00"x"'

wb = Workbook()
def sheet(name, widths, first=False):
    ws = wb.active if first else wb.create_sheet(name)
    ws.title = name; ws.sheet_view.showGridLines = False
    for i, w in enumerate(widths, 1): ws.column_dimensions[L(i)].width = w
    return ws
def put(ws, ref, v, font=f_base, fmt=None, fill=None, wrap=False, align=None):
    c = ws[ref]; c.value = v; c.font = font
    if fmt: c.number_format = fmt
    if fill: c.fill = fill
    if wrap or align: c.alignment = Alignment(wrap_text=wrap, horizontal=align, vertical="top")
    return c
def header(ws, row, vals, col=1):
    for j, v in enumerate(vals):
        c = put(ws, f"{L(col + j)}{row}", v, f_bold, fill=HEAD); c.alignment = Alignment(horizontal="center" if j else "left", vertical="center", wrap_text=True)

# ====================================================================== Asumsi
A = {}
wa = sheet("Asumsi", [16, 52, 14, 16, 24, 62])
rows = [
  ("scen", "Skenario yang dihitung (1 = gerbang lolos, 2 = gerbang gagal)", 1, "pilihan", "Pilihan", "1 = rencana A, anggaran S2 naik. 2 = rencana B, anggaran tetap Rp1 juta per bulan"),
  ("reach_reel", "Jangkauan organik rata-rata per reel", round(I["reach_mean"]["Reel"]), "akun", "Data 2026", f"Rata-rata {I['reach_n']['Reel']} reel organik Jul sampai Nov 2026"),
  ("reach_car", "Jangkauan organik rata-rata per carousel", round(I["reach_mean"]["Carousel"]), "akun", "Data 2026", f"Rata-rata {I['reach_n']['Carousel']} carousel organik Jul sampai Nov 2026"),
  ("reach_img", "Jangkauan organik rata-rata per gambar tunggal", round(I["reach_mean"]["Gambar"]), "akun", "Data 2026", f"Rata-rata {I['reach_n']['Gambar']} gambar organik Jul sampai Nov 2026 (termasuk satu post rekrutmen 18 ribu)"),
  ("rate_reel", "Follow per 1.000 jangkauan, reel (topik dasar, S2)", I["format_rate_per_1k"]["Reel"][1], "follow", "Model 2026", "Median model binomial negatif berhierarki (forecast_2027.py)"),
  ("rate_car", "Follow per 1.000 jangkauan, carousel", I["format_rate_per_1k"]["Carousel"][1], "follow", "Model 2026", "Idem"),
  ("rate_img", "Follow per 1.000 jangkauan, gambar tunggal", I["format_rate_per_1k"]["Gambar"][1], "follow", "Model 2026", "Idem"),
  ("kept", "Faktor follower bertahan per follow dari post organik", I["kept_factor"], "x", "Data 2026", f"Follower yang bergabung Jul sampai Okt 2026 dan masih ada ({I['kept_join']}) dibagi follow dari post ({I['kept_post_follows']})"),
  ("cpf", "Biaya iklan per follow dari boost reel", P["cpf_median"], "Rp", "Estimasi", "Aturan deck: boost hanya reel yang sudah ≥ 6 follow per 1.000, hentikan bila > Rp5.000. 2026: Rp11.600 (batas atas)"),
  ("cpc", "Biaya iklan per chat calon klien (DM + WA)", P["cpc_median"], "Rp", "Data 2026", "Deck: Rp24 sampai 34 ribu per chat di 2026"),
  ("nonad", "Chat bukan dari iklan per bulan", round(I["funnel"]["nonad_per_month"], 1), "chat", "Data 2026", "Rekap leads Agu sampai Nov 2026: 70 chat tanpa label iklan dalam 3,8 bulan"),
  ("f_ad", "Chat iklan yang mengisi formulir", I["funnel"]["forms_ad"] / I["funnel"]["chats_ad"], "%", "Data 2026", f"{I['funnel']['forms_ad']} dari {I['funnel']['chats_ad']} chat berlabel iklan, Agu sampai Nov 2026"),
  ("f_non", "Chat lain yang mengisi formulir", I["funnel"]["forms_nonad"] / I["funnel"]["chats_nonad"], "%", "Data 2026", f"{I['funnel']['forms_nonad']} dari {I['funnel']['chats_nonad']} chat lain, Agu sampai Nov 2026"),
  ("p_paid", "Pendaftar yang membayar sesi", I["funnel"]["paid"] / I["funnel"]["registered"], "%", "Data 2026", f"{I['funnel']['paid']} dari {I['funnel']['registered']} pendaftar B2C, Agu sampai Nov 2026"),
  ("w_ad", "Porsi chat iklan dalam campuran 2026 (untuk mengukur kelipatan)", I["funnel"]["chats_ad"] / (I["funnel"]["chats_ad"] + I["funnel"]["chats_nonad"]), "%", "Data 2026", "Campuran sumber dikunci supaya kelipatan tidak berubah hanya karena porsi iklan naik"),
  ("x_ad", "Perbaikan Q1: kelipatan chat iklan → formulir", P["fix"]["form_ad"], "x", "Rencana", "4,9% menjadi sekitar 20%: skrip balasan, tindak lanjut ≤ 24 jam, link formulir di WA"),
  ("x_non", "Perbaikan Q1: kelipatan chat lain → formulir", P["fix"]["form_nonad"], "x", "Rencana", "27% menjadi sekitar 39%"),
  ("x_paid", "Perbaikan Q1: kelipatan formulir → bayar", P["fix"]["paid"], "x", "Rencana", "43% menjadi sekitar 65%: pengingat bayar, jadwal ditawarkan di chat yang sama"),
  ("target", "Target kelipatan lead → klien berbayar di akhir Q1", P["fix_target"], "x", "Rencana", "Permintaan strategi: 2,5x"),
  ("price", "Harga rata-rata satu sesi B2C", P["price"], "Rp", "Data 2026", "Median sesi berbayar 2026, tanpa biaya admin"),
  ("spc", "Sesi per klien", P["sessions_per_client"], "sesi", "Data 2026", "18 sesi dari 16 klien berbayar 2026"),
  ("roas", "ROAS minimum iklan chat", P["roas_min"], "x", "Aturan", "Aturan yang sudah dipakai: iklan dipertahankan bila menghasilkan ≥ 1,7x biayanya"),
  ("start", "Follower awal Januari 2027", P["start_followers"], "akun", "Estimasi", "3.838 per 24 Nov 2026 + sekitar 290 untuk Desember"),
]
put(wa, "A1", "Asumsi model proyeksi 2027", f_h1)
put(wa, "A2", "Biru = angka yang boleh diubah. Kuning = pilihan skenario atau estimasi yang perlu dikonfirmasi.", f_note)
header(wa, 4, ["Kunci", "Asumsi", "Nilai", "Satuan", "Status", "Sumber"])
for i, (k, item, v, unit, st, src) in enumerate(rows, 5):
    A[k] = f"Asumsi!$C${i}"
    put(wa, f"A{i}", k); put(wa, f"B{i}", item, wrap=True)
    fmt = PCT if unit == "%" else (X2 if unit == "x" else (RP if unit == "Rp" else ('#,##0.00' if isinstance(v, float) else NUM0)))
    put(wa, f"C{i}", v, f_in, fmt, YEL if st in ("Estimasi", "Pilihan") else None)
    put(wa, f"D{i}", unit); put(wa, f"E{i}", st); put(wa, f"F{i}", src, wrap=True)
    for c in "ABCDEF": wa[f"{c}{i}"].border = thin
r0 = len(rows) + 6
put(wa, f"B{r0}", "Garis dasar lead → klien berbayar 2026 (campuran sumber 2026)", f_bold)
put(wa, f"C{r0}", f"={A['w_ad']}*{A['f_ad']}*{A['p_paid']}+(1-{A['w_ad']})*{A['f_non']}*{A['p_paid']}", f_base, PCT)
A["base"] = f"Asumsi!$C${r0}"
put(wa, f"F{r0}", "Klien berbayar dibagi chat tercatat, Agu sampai Nov 2026 (10 dari 131)", wrap=True)
put(wa, f"B{r0+1}", "Target lead → klien berbayar di akhir Q1", f_bold)
put(wa, f"C{r0+1}", f"={A['base']}*{A['target']}", f_base, PCT); A["target_rate"] = f"Asumsi!$C${r0+1}"

# ====================================================================== Rencana_Bulanan
wr = sheet("Rencana_Bulanan", [44] + [10] * 12 + [12])
put(wr, "A1", "Rencana bulanan 2027: anggaran iklan dan jumlah post", f_h1)
put(wr, "A2", "Biru = rencana yang boleh diubah. Anggaran S2 rencana A hanya berlaku bila gerbang akhir Q1 lolos (lihat sheet Gerbang).", f_note)
header(wr, 4, ["Bulan"] + MON + ["Total"])
RB = {}
def rrow(r, key, label, vals=None, formula=None, fmt=NUM0, total=True, font=f_in):
    RB[key] = r; put(wr, f"A{r}", label, wrap=True)
    for m in range(12):
        col = L(m + 2)
        v = formula(col, m) if formula else vals[m]
        put(wr, f"{col}{r}", v, f_base if formula else font, fmt)
    if total: put(wr, f"N{r}", f"=SUM(B{r}:M{r})", f_bold, fmt)
    for c in range(1, 15): wr.cell(r, c).border = thin
rrow(5, "bud_a", "Anggaran iklan rencana A (Rp)", [round(x) for x in P["budget"]["A"]], fmt=RP)
rrow(6, "bud_b", "Anggaran iklan rencana B (Rp)", [round(x) for x in P["budget"]["B"]], fmt=RP)
rrow(7, "bud", "Anggaran yang dihitung (Rp)", formula=lambda c, m: f"=IF({A['scen']}=1,{c}5,{c}6)", fmt=RP)
rrow(8, "chat_sh", "Porsi anggaran untuk iklan chat", P["chat_share"], fmt=PCT, total=False)
rrow(9, "chat_rp", "Iklan chat (Rp)", formula=lambda c, m: f"={c}7*{c}8", fmt=RP)
rrow(10, "boost_rp", "Boost reel pemenang (Rp)", formula=lambda c, m: f"={c}7-{c}9", fmt=RP)
rrow(12, "reel", "Reels per bulan", P["formats"]["Reel"])
rrow(13, "car", "Carousel per bulan", P["formats"]["Carousel"])
rrow(14, "img", "Gambar tunggal per bulan (B2B, rekrutmen)", P["formats"]["Gambar"])
rrow(15, "posts", "Total post feed", formula=lambda c, m: f"=SUM({c}12:{c}14)")
rrow(17, "ramp", "Bagian perbaikan alur yang sudah berjalan (rencana A)", P["ramp"], fmt=PCT, total=False)
put(wr, "A19", "Q2 sengaja kecil: deck menetapkan maksimal 10% anggaran tahunan di Q2, kuartal termahal per chat di 2026.", f_note)

# ====================================================================== Mix_Topik
wt = sheet("Mix_Topik", [30, 10, 12, 14, 14, 11, 11, 18, 9, 9, 11, 12, 12])
put(wt, "A1", "Porsi topik sepanjang 2027", f_h1)
put(wt, "A2", "Rasio follow dibanding topik harga diri & emosi pada jangkauan yang sama. Topik dengan post sedikit ditarik ke rata-rata (efek acak empirical Bayes).", f_note)
header(wt, 4, ["Topik", "Post 2026", "Rasio mentah", "Bobot data sendiri", "Rasio setelah ditarik", "Rendah (P10)", "Tinggi (P90)", "Peran", "Min", "Maks", "Porsi 2027", "Post per bulan", "Post per tahun"])
tops = {t["topic"]: t for t in J["topics"]}
order = ["Work stress & burnout", "Career & study direction", "Self-worth & emotions", "Parenting & child", "Love & relationships",
         "Psychologist & service intro", "B2B & institutions", "Events & media", "Hiring & volunteer"]
bounds = {"Work stress & burnout": (0.10, 0.25), "Career & study direction": (0.20, 0.30), "Self-worth & emotions": (0.10, 0.25),
          "Parenting & child": (0.05, 0.15), "Love & relationships": (0.03, 0.05)}
for i, t in enumerate(order, 5):
    x = tops[t]
    vals = [TOPIC_ID[t], x["posts"], x["raw_rr"], x["shrink_weight"], x["rr"], x["rr_lo"], x["rr_hi"]]
    for j, v in enumerate(vals): put(wt, f"{L(j+1)}{i}", v, f_base, [None, NUM0, X2, PCT, X2, X2, X2][j])
    role = "Menambah follower" if t in bounds else "Tugas tetap (chat, B2B, rekrutmen)"
    put(wt, f"H{i}", role, wrap=True)
    if t in bounds: put(wt, f"I{i}", bounds[t][0], f_in, PCT); put(wt, f"J{i}", bounds[t][1], f_in, PCT)
    put(wt, f"K{i}", J["topic_mix"][t], f_in, PCT)
    put(wt, f"L{i}", f"=K{i}*'Rencana_Bulanan'!$N$15/12", f_base, NUM1)
    put(wt, f"M{i}", f"=K{i}*'Rencana_Bulanan'!$N$15", f_base, NUM0)
    for c in range(1, 14): wt.cell(i, c).border = thin
last = 4 + len(order)
put(wt, f"A{last+1}", "Total", f_bold); put(wt, f"K{last+1}", f"=SUM(K5:K{last})", f_bold, PCT)
put(wt, f"L{last+1}", f"=SUM(L5:L{last})", f_bold, NUM1); put(wt, f"M{last+1}", f"=SUM(M5:M{last})", f_bold, NUM0)
put(wt, f"A{last+3}", "Pengali topik untuk follow (rata-rata tertimbang)", f_bold)
put(wt, f"K{last+3}", f"=SUMPRODUCT(K5:K{last},E5:E{last})", f_bold, X2); A["tmult"] = f"Mix_Topik!$K${last+3}"
put(wt, f"A{last+5}", "Cara porsi dihitung: topik bertugas tetap mendapat porsi sesuai tugasnya (20% gabungan). Sisa 80% dibagi sebanding dengan rasio setelah ditarik, lalu dibatasi min dan maks supaya feed tidak dikuasai satu topik. Anak & orang tua dibatasi 15% karena baru 6 post di 2026.", f_note, wrap=True)
wt.merge_cells(f"A{last+5}:M{last+5}"); wt.row_dimensions[last + 5].height = 40

# ====================================================================== Proyeksi
wp = sheet("Proyeksi", [48] + [10] * 12 + [12])
put(wp, "A1", "Proyeksi bulanan 2027 (model titik, rumus)", f_h1)
put(wp, "A2", "Semua angka di sheet ini dihitung dari Asumsi, Rencana_Bulanan, dan Mix_Topik. Rentang ketidakpastian ada di sheet Simulasi.", f_note)
put(wp, "A3", "=\"Skenario dihitung: \"&IF(" + A["scen"] + "=1,\"A (gerbang lolos, anggaran S2 naik)\",\"B (gerbang gagal, anggaran tetap)\")", f_bold)
header(wp, 4, ["Bulan"] + MON + ["Total"])
PR = {}
RBs = lambda key, c: f"'Rencana_Bulanan'!{c}{RB[key]}"
def prow(r, key, label, formula, fmt=NUM0, total="sum", bold=False):
    PR[key] = r; put(wp, f"A{r}", label, f_bold if bold else f_base, wrap=True)
    for m in range(12):
        col = L(m + 2); put(wp, f"{col}{r}", formula(col, m), f_bold if bold else f_base, fmt)
    if total == "sum": put(wp, f"N{r}", f"=SUM(B{r}:M{r})", f_bold, fmt)
    elif total: put(wp, f"N{r}", total.format(r=r), f_bold, fmt)
    for c in range(1, 15): wp.cell(r, c).border = thin
def sec(r, t): put(wp, f"A{r}", t, f_h2)
sec(5, "Follower")
prow(6, "f_org", "Follow dari post organik", lambda c, m: f"=({RBs('reel', c)}*{A['reach_reel']}*{A['rate_reel']}+{RBs('car', c)}*{A['reach_car']}*{A['rate_car']}+{RBs('img', c)}*{A['reach_img']}*{A['rate_img']})/1000*{A['tmult']}", NUM0)
prow(7, "f_boost", "Follow dari boost reel", lambda c, m: f"={RBs('boost_rp', c)}/{A['cpf']}", NUM0)
prow(8, "kept", "Follower baru yang bertahan", lambda c, m: f"={c}6*{A['kept']}+{c}7", NUM0, bold=True)
prow(9, "cum", "Total follower akhir bulan", lambda c, m: (f"={A['start']}+B8" if m == 0 else f"={L(m+1)}9+{c}8"), NUM0, total="=M{r}")
sec(11, "Chat calon klien")
prow(12, "ch_ad", "Chat dari iklan", lambda c, m: f"={RBs('chat_rp', c)}/{A['cpc']}", NUM0)
prow(13, "ch_non", "Chat bukan iklan (organik, relasi, website)", lambda c, m: f"={A['nonad']}", NUM0)
prow(14, "ch", "Total chat (lead)", lambda c, m: f"={c}12+{c}13", NUM0, bold=True)
sec(16, "Alur chat → formulir → bayar")
prow(17, "k", "Bagian perbaikan yang berjalan", lambda c, m: f"=IF({A['scen']}=1,{RBs('ramp', c)},0)", PCT, total=None)
prow(18, "r_ad", "Chat iklan → formulir", lambda c, m: f"=MIN(1,{A['f_ad']}*(1+({A['x_ad']}-1)*{c}17))", PCT, total=None)
prow(19, "r_non", "Chat lain → formulir", lambda c, m: f"=MIN(1,{A['f_non']}*(1+({A['x_non']}-1)*{c}17))", PCT, total=None)
prow(20, "r_paid", "Formulir → bayar", lambda c, m: f"=MIN(1,{A['p_paid']}*(1+({A['x_paid']}-1)*{c}17))", PCT, total=None)
prow(21, "forms", "Formulir masuk", lambda c, m: f"={c}12*{c}18+{c}13*{c}19", NUM1)
prow(22, "cl", "Klien berbayar", lambda c, m: f"={c}21*{c}20", NUM1, bold=True)
prow(23, "cl_ad", "Klien berbayar dari iklan chat", lambda c, m: f"={c}12*{c}18*{c}20", NUM1)
prow(24, "rate", "Lead → klien berbayar (campuran sumber 2026)", lambda c, m: f"=({A['w_ad']}*{c}18+(1-{A['w_ad']})*{c}19)*{c}20", PCT, total=None)
prow(25, "mult", "Kelipatan dibanding 2026", lambda c, m: f"={c}24/{A['base']}", X2, total=None)
sec(27, "Uang")
prow(28, "rev_ad", "Pendapatan sesi dari klien iklan chat (Rp)", lambda c, m: f"={c}23*{A['price']}*{A['spc']}", RP)
prow(29, "roas", "ROAS iklan chat", lambda c, m: f"=IF({RBs('chat_rp', c)}=0,0,{c}28/{RBs('chat_rp', c)})", X2, total="=IF('Rencana_Bulanan'!N9=0,0,N28/'Rencana_Bulanan'!N9)")
prow(30, "cpk", "Biaya iklan per follower bertahan (Rp)", lambda c, m: f"=IF({c}8=0,0,'Rencana_Bulanan'!{c}7/{c}8)", RP, total="=IF(N8=0,0,'Rencana_Bulanan'!N7/N8)")
put(wp, "A32", "Catatan: model titik memakai nilai tengah setiap asumsi, jadi angkanya dekat dengan P50 di sheet Simulasi tetapi tidak sama persis.", f_note)

# ====================================================================== Gerbang
wg = sheet("Gerbang", [52, 16, 14, 18, 18, 40])
put(wg, "A1", "Gerbang akhir Q1: anggaran S2 hanya naik bila konversi terjadi", f_h1)
put(wg, "A2", "Isi kolom kuning dengan angka aktual setelah 31 Maret 2027. Selama kosong, kolom status memakai proyeksi.", f_note)
header(wg, 4, ["Syarat", "Proyeksi", "Ambang", "Angka aktual Q1 2027", "Status", "Cara mengukur"])
gates = [
  ("Kelipatan lead → klien berbayar di bulan Maret", "=Proyeksi!D25", f"={A['target']}", X2, "Klien berbayar dibagi chat tercatat bulan Maret, dibanding 7,6% di 2026"),
  ("ROAS iklan chat Februari dan Maret (Januari = bulan persiapan)", "=IF(SUM('Rencana_Bulanan'!C9:D9)=0,0,SUM(Proyeksi!C28:D28)/SUM('Rencana_Bulanan'!C9:D9))", f"={A['roas']}", X2, "Pendapatan sesi dari chat berkode kampanye iklan dibagi belanja iklan chat. Aturan 1,7x memakai harga sesi, bukan bagian TJ (40%)"),
  ("Chat yang tercatat sampai hasil akhir (bayar atau tidak)", 1, 0.9, PCT, "Admin mencatat setiap chat DM dan WA beserta kode kampanye"),
]
for i, (lab, proj, thr, fmt, how) in enumerate(gates, 5):
    put(wg, f"A{i}", lab, wrap=True); put(wg, f"B{i}", proj, f_base if isinstance(proj, str) else f_in, fmt)
    put(wg, f"C{i}", thr, f_base if isinstance(thr, str) else f_in, fmt)
    put(wg, f"D{i}", None, f_in, fmt, YEL)
    put(wg, f"E{i}", f'=IF(IF(D{i}="",B{i},D{i})>=C{i},"Lolos","Belum lolos")', f_bold)
    put(wg, f"F{i}", how, wrap=True)
    for c in range(1, 7): wg.cell(i, c).border = thin
put(wg, "A9", "Keputusan untuk Q2 dan semester 2", f_h2)
put(wg, "A10", '=IF(AND(E5="Lolos",E6="Lolos",E7="Lolos"),"Lanjut ke rencana A: Q2 tetap Rp2 juta, S2 naik ke Rp2,5 juta per bulan (iklan chat 60%).","Tetap di rencana B: anggaran tidak dinaikkan, tetap Rp1 juta per bulan. Perbaiki alur dulu dan cek lagi akhir Juni.")', f_bold, wrap=True)
wg.merge_cells("A10:F10"); wg.row_dimensions[10].height = 32
GA = R["A"]["gate"]
put(wg, "A12", "Peluang lolos menurut simulasi (rencana A, bila perbaikan Q1 dijalankan)", f_h2)
header(wg, 13, ["Ukuran", "P10", "P50", "P90", "Peluang lolos", ""])
for i, (lab, key, pk) in enumerate([("Kelipatan Maret", "mult_march", "p_mult_ok"), ("ROAS iklan chat Feb sampai Mar", "roas_q1", "p_roas_ok")], 14):
    put(wg, f"A{i}", lab)
    for j, v in enumerate(GA[key]): put(wg, f"{L(j+2)}{i}", v, f_base, X2)
    put(wg, f"E{i}", GA[pk], f_base, PCT)
put(wg, "A16", "Kedua syarat sekaligus"); put(wg, "E16", GA["p_both"], f_bold, PCT)
put(wg, "A18", "Februari dan Maret hanya menghasilkan sekitar 5 klien dari iklan chat, jadi ROAS di gerbang sangat bergoyang. Bila kelipatan lolos tetapi ROAS hampir lolos, keputusan S2 boleh menunggu data April sampai Juni.", f_note, wrap=True)
wg.merge_cells("A18:F18"); wg.row_dimensions[18].height = 30

# ====================================================================== Mix_Format
wf = sheet("Mix_Format", [40] + [10] * 12 + [12])
put(wf, "A1", "Porsi format dan iklan per bulan 2027", f_h1)
put(wf, "A2", "Reels 3,2x lebih banyak follow dibanding carousel pada jangkauan yang sama (2026). Porsi reels naik bertahap sesuai kemampuan produksi tim.", f_note)
header(wf, 4, ["Bulan"] + MON + ["Setahun"])
fm = [("Porsi reels", "reel"), ("Porsi carousel", "car"), ("Porsi gambar tunggal", "img")]
for i, (lab, key) in enumerate(fm, 5):
    put(wf, f"A{i}", lab)
    for m in range(12):
        c = L(m + 2); put(wf, f"{c}{i}", f"='Rencana_Bulanan'!{c}{RB[key]}/'Rencana_Bulanan'!{c}15", f_base, PCT)
    put(wf, f"N{i}", f"='Rencana_Bulanan'!N{RB[key]}/'Rencana_Bulanan'!N15", f_bold, PCT)
put(wf, "A9", "Anggaran iklan (Rp)", f_bold)
put(wf, "A10", "Iklan chat (wajah psikolog + tawaran sesi)"); put(wf, "A11", "Boost reel pemenang (≥ 6 follow per 1.000 dalam 48 jam)")
put(wf, "A12", "Porsi iklan chat"); put(wf, "A13", "Porsi boost reel")
for m in range(13):
    c = L(m + 2); src = "N" if m == 12 else c
    put(wf, f"{c}9", f"='Rencana_Bulanan'!{src}7", f_bold, RP)
    put(wf, f"{c}10", f"='Rencana_Bulanan'!{src}9", f_base, RP); put(wf, f"{c}11", f"='Rencana_Bulanan'!{src}10", f_base, RP)
    put(wf, f"{c}12", f"=IF({c}9=0,0,{c}10/{c}9)", f_base, PCT); put(wf, f"{c}13", f"=IF({c}9=0,0,{c}11/{c}9)", f_base, PCT)
put(wf, "A15", "Stories tidak masuk hitungan follower. Tugasnya kedekatan dan chat: tanya-jawab, polling, dan tawaran layanan diletakkan di stories, bukan di caption feed.", f_note)

# ====================================================================== Simulasi
ws = sheet("Simulasi", [40, 8] + [9] * 12 + [11])
put(ws, "A1", "Rentang hasil simulasi (5.000 putaran, nilai dari forecast_2027.py)", f_h1)
put(ws, "A2", "P10 = 1 dari 10 kemungkinan hasilnya lebih rendah. P50 = nilai tengah. P90 = hanya 1 dari 10 kemungkinan lebih tinggi. Ini nilai, bukan rumus.", f_note)
r = 4
for scn, lab in [("A", "Rencana A: gerbang lolos, anggaran Rp20 juta"), ("B", "Rencana B: gerbang gagal, anggaran Rp11 juta")]:
    put(ws, f"A{r}", lab, f_h2); r += 1
    header(ws, r, ["Ukuran", ""] + MON + ["Setahun"]); r += 1
    for key, name in [("kept", "Follower baru bertahan"), ("cum_followers", "Total follower"), ("chats", "Chat (lead)"), ("clients", "Klien berbayar")]:
        for p in ["p10", "p50", "p90"]:
            put(ws, f"A{r}", name if p == "p10" else ""); put(ws, f"B{r}", p.upper())
            for m in range(12): put(ws, f"{L(m+3)}{r}", R[scn][key][p][m], f_bold if p == "p50" else f_base, NUM0)
            if key == "cum_followers": put(ws, f"O{r}", R[scn]["year"]["end_followers"][["p10", "p50", "p90"].index(p)], f_bold, NUM0)
            else: put(ws, f"O{r}", R[scn]["year"][key][["p10", "p50", "p90"].index(p)], f_bold, NUM0)
            if p == "p50":
                for c in range(1, 16): ws.cell(r, c).fill = BAND
            r += 1
    r += 1

# ====================================================================== Ringkasan (first tab)
wsum = wb.create_sheet("Ringkasan", 0); wsum.sheet_view.showGridLines = False
for i, w in enumerate([46, 16, 16, 16, 16, 16], 1): wsum.column_dimensions[L(i)].width = w
put(wsum, "A1", "Proyeksi Instagram 2027: follower dan lead dengan anggaran iklan Rp20 juta", f_h1)
put(wsum, "A2", "Q1 memperbaiki alur chat → formulir → bayar. Anggaran S2 hanya naik bila gerbang akhir Maret lolos.", f_note)
header(wsum, 4, ["Hasil setahun (P50, rentang P10 sampai P90)", "Rencana A", "Rentang A", "Rencana B", "Rentang B", ""])
fmt_rng = lambda v: f"{v[0]:,.0f} sampai {v[2]:,.0f}".replace(",", ".")
items = [("Anggaran iklan (Rp)", "spend"), ("Follower baru yang bertahan", "kept"), ("   dari boost reel", "kept_boost"),
         ("Total follower akhir 2027", "end_followers"), ("Chat calon klien (lead)", "chats"), ("Klien konseling berbayar", "clients"),
         ("   dari iklan chat", "clients_ad")]
for i, (lab, key) in enumerate(items, 5):
    put(wsum, f"A{i}", lab)
    for col, s in [("B", "A"), ("D", "B")]:
        v = R[s]["year"][key]; put(wsum, f"{col}{i}", v[1], f_bold, RP if key == "spend" else NUM0)
        put(wsum, f"{chr(ord(col)+1)}{i}", "" if key == "spend" else fmt_rng(v))
    for c in range(1, 6): wsum.cell(i, c).border = thin
put(wsum, "A13", "Model titik untuk skenario yang dipilih di Asumsi (rumus)", f_h2)
for i, (lab, ref, fmt) in enumerate([("Follower baru yang bertahan", "=Proyeksi!N8", NUM0), ("Total follower akhir 2027", "=Proyeksi!N9", NUM0),
                                     ("Chat calon klien", "=Proyeksi!N14", NUM0), ("Klien berbayar", "=Proyeksi!N22", NUM1),
                                     ("Kelipatan lead → klien di Maret", "=Proyeksi!D25", X2), ("ROAS iklan chat setahun", "=Proyeksi!N29", X2)], 14):
    put(wsum, f"A{i}", lab); put(wsum, f"B{i}", ref, f_link, fmt)
put(wsum, "A21", "Pembanding 2026 (Jan sampai Nov)", f_h2)
for i, (lab, v) in enumerate([("Follower baru yang bertahan", "2.517 (229 per bulan)"), ("Chat calon klien", "±30 per bulan (DM + WA)"),
                               ("Klien konseling berbayar", "16 klien, 18 sesi"), ("Belanja iklan", "Rp10,45 juta")], 22):
    put(wsum, f"A{i}", lab); put(wsum, f"B{i}", v)
put(wsum, "A27", "Catatan penting", f_h2)
notes = ["Rencana ini masih per tahun dan per semester. Nanti perlu dipecah per kuartal, termasuk kalender konten dan target per kuartal.",
         "Anggaran iklan tidak dinaikkan bila konversi tidak terjadi. Bila gerbang akhir Q1 gagal, anggaran tetap Rp1 juta per bulan (rencana B, total sekitar Rp11 juta).",
         f"Model ini cenderung konservatif: dengan input Jul sampai Okt 2026, model memperkirakan {J['backtest']['model_kept_per_month']} follower bertahan per bulan, sedangkan aktualnya {J['backtest']['actual_kept_per_month']}.",
         "Konversi 2026 dihitung dari data Agu sampai Nov 2026 saja (131 chat, 10 klien berbayar), karena sebelum Agustus rekap leads belum lengkap."]
for i, n in enumerate(notes, 28):
    put(wsum, f"A{i}", f"{i-27}. {n}", f_base, wrap=True); wsum.merge_cells(f"A{i}:F{i}"); wsum.row_dimensions[i].height = 30

# ====================================================================== Catatan_Metode
wm = sheet("Catatan_Metode", [120])
put(wm, "A1", "Metode, alasan tidak memakai machine learning, dan batasan", f_h1)
txt = [
 ("Struktur model", True),
 ("Model disusun bertingkat: anggaran per bulan → jumlah post per format → jangkauan → follow per 1.000 jangkauan → follower bertahan. Di cabang lain: anggaran iklan chat → chat → formulir → bayar.", False),
 ("Follow per 1.000 jangkauan diestimasi dengan regresi binomial negatif (format dan semester sebagai efek tetap, topik sebagai efek acak). Topik dengan post sedikit ditarik ke rata-rata, sehingga satu post yang kebetulan ramai tidak menentukan rencana setahun.", False),
 ("Konversi chat → formulir dipisah menurut sumber (iklan dan bukan iklan) karena bedanya besar: 4,9% dan 27%. Setiap tingkat konversi diambil dari distribusi beta, jadi ketidakpastiannya ikut terbawa.", False),
 ("Simulasi Monte Carlo 5.000 putaran menghasilkan rentang P10, P50, dan P90 per bulan.", False),
 ("Kenapa bukan forecast machine learning", True),
 ("1. Datanya terlalu sedikit. Kita punya 11 bulan data 2026, dan alur chat baru tercatat rapi sejak Agustus. Model deret waktu atau machine learning akan belajar dari sekitar 11 titik dan mudah overfit.", False),
 ("2. Kita sudah mencobanya. Di deck (slide 41), model gradient boosting tidak bisa menebak follow dari topik atau format lebih baik dari tebakan rata-rata.", False),
 ("3. Rencana 2027 mengubah inputnya sendiri: reels lebih banyak, anggaran baru, alur chat yang diperbaiki. Model yang hanya meneruskan pola bulan lalu tidak bisa menjawab pertanyaan 'bagaimana kalau'. Model berbasis tingkat konversi bisa.", False),
 ("4. Setiap angka di model ini bisa dilacak ke sumbernya dan bisa diubah tim di sheet Asumsi. Itu sulit dilakukan dengan model kotak hitam.", False),
 ("Excel hanya lapisan tampilan dan skenario. Estimasi statistik dan simulasinya dijalankan di Python (SocialMediaTracking/analysis/forecast_2027.py).", False),
 ("Batasan", True),
 ("Jangkauan per reel diasumsikan sama dengan rata-rata S2 2026. Bila kita memposting dua kali lebih banyak reels, jangkauan per reel bisa turun. Model belum menghitung efek itu.", False),
 ("Biaya per follow dari boost (Rp6.000) adalah estimasi dari aturan boost di deck. Data 2026 untuk boost yang mengikuti aturan itu belum ada.", False),
 ("Kenaikan konversi di Q1 adalah rencana, bukan hasil data. Simulasi menganggap perbaikan bisa terwujud antara 75% dan 115% dari rencana.", False),
 ("Klien berbayar dihitung per bulan chat masuk. Jeda antara chat dan pembayaran belum dimodelkan.", False),
 ("Rencana masih per semester. Rincian per kuartal menyusul.", False),
]
for i, (t, h) in enumerate(txt, 3):
    put(wm, f"A{i}", t, f_h2 if h else f_base, wrap=True)

for w in wb.worksheets: w.sheet_properties.tabColor = {"Ringkasan": "9B3809", "Asumsi": "5A6D93", "Rencana_Bulanan": "5A6D93", "Gerbang": "9B3809"}.get(w.title, "E8D4AC")
wb.save(OUT); print("saved", OUT)
