"""Builds the internal RAB workbook (cost, price, margin) for the CBP Rupiah 2027 design program, Bali 10-12 Des 2026.

Run:  python build_rab.py   (needs openpyxl). Output lands one folder up.
Lines and assumptions come from rab_data.py. Blue cells are inputs, every other number is a formula.
Open the file in Excel once (or run with --recalc) so the cached values exist.
"""
import subprocess
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import rab_data as R

OUT = Path(__file__).resolve().parent.parent / "[INTERNAL] RAB dan Margin - BI CBP Rupiah 2027 Bali.xlsx"

RP = '"Rp"#,##0;[Red]-"Rp"#,##0'
PCT = "0.0%"
TIMES = '0.00"x"'
BLUE = Font(name="Calibri", color="0000FF")
BOLD = Font(name="Calibri", bold=True)
WHITE_BOLD = Font(name="Calibri", bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor="104A70")
GROUP_FILL = PatternFill("solid", fgColor="F6E3B6")
KEY_FILL = PatternFill("solid", fgColor="FFF2CC")
RED_FILL = PatternFill("solid", fgColor="F8D7CF")
THIN = Side(style="thin", color="B7BFCF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")


def header(ws, row, labels):
    for i, label in enumerate(labels, start=1):
        c = ws.cell(row=row, column=i, value=label)
        c.font, c.fill, c.alignment, c.border = WHITE_BOLD, HEAD_FILL, WRAP, BOX


def widths(ws, ws_widths):
    for i, w in enumerate(ws_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def title(ws, text, sub=None):
    ws["A1"] = text
    ws["A1"].font = Font(name="Calibri", bold=True, size=13)
    if sub:
        ws["A2"] = sub
        ws["A2"].font = Font(name="Calibri", italic=True, color="6B7A99")


wb = Workbook()

# ---------------------------------------------------------------- Asumsi
asm = wb.active
asm.title = "Asumsi"
title(asm, "ASUMSI - BI CBP Rupiah 2027, Bali 10-12 Des 2026 (INTERNAL, bukan untuk klien)", "Sel biru = input.")
header(asm, 3, ["Asumsi", "Nilai", "Satuan", "Sumber / catatan"])
ASSUMPTIONS = [
    ("pkp", "Status pajak Teman Journey", "Non-PKP", "-", "Tidak memungut PPN (sama dengan proposal BSN dan Jampurnas)"),
    ("pph23", "PPh 23 dipotong BI", R.PPH23, "%", "Dihitung sebagai biaya (konservatif), sama dengan RAB Jampurnas dan Fit and Proper"),
    ("komisi", "Komisi (% dari profit kotor)", R.KOMISI, "%", "0%: proyek ditangani langsung, tanpa komisi (Galih 1 Des 2026)"),
    ("kontrak", "Nilai kontrak disepakati dengan BI", R.CONTRACT_PRICE, "Rp", "Galih 4 Des 2026. Management fee = nilai kontrak - subtotal harga"),
    ("fee", "Management fee draf (% dari biaya, hanya untuk pembanding draf)", R.MGMT_FEE, "%", "Dari draf RAB 10-12 Des"),
    ("galih", "Management fee Galih (% dari nilai kontrak, biaya)", R.GALIH_FEE, "%", "Biaya internal, dibayar ke Galih (1 Des 2026). Tidak tampil ke BI"),
    ("m_floor", "Batas bawah margin nett", R.MARGIN_FLOOR, "%", "Usulan. Proyek ini banyak biaya titipan (tiket, narasumber)"),
    ("m_target", "Target margin nett", R.MARGIN_TARGET, "%", "Margin nett model TJ 2027 v15 (26,1%)"),
]
A = {}
for r, (key, label, value, unit, src) in enumerate(ASSUMPTIONS, start=4):
    asm.cell(row=r, column=1, value=label)
    c = asm.cell(row=r, column=2, value=value)
    c.font = BLUE
    if unit == "%":
        c.number_format = PCT
    elif unit == "Rp":
        c.number_format = RP
    asm.cell(row=r, column=3, value=unit)
    asm.cell(row=r, column=4, value=src).alignment = WRAP
    for col in range(1, 5):
        asm.cell(row=r, column=col).border = BOX
    A[key] = f"Asumsi!$B${r}"
widths(asm, [42, 14, 10, 90])

# ---------------------------------------------------------------- RAB (cost and price per line)
rab = wb.create_sheet("RAB")
title(rab, "RAB INTERNAL - biaya (yang dibayar TJ) dan harga (yang diajukan ke BI)",
      "Harga satuan = biaya satuan x (1 + markup). Baris Tahap 1 bertanda 'tetap' memakai harga tetap (biaya tim Rp0 untuk sementara).")
cols = ["Kode", "Komponen", "Qty", "Unit", "Frq", "Unit", "Biaya satuan", "Biaya total", "Markup", "Harga satuan ke BI",
        "Harga total ke BI", "Selisih (harga - biaya)", "Catatan"]
header(rab, 4, cols)
r = 5
rab_row, group_rows = {}, {}
for g, gname in R.GROUPS.items():
    members = [l for l in R.LINES if l[1] == g]
    gr = r
    rab.cell(row=gr, column=1, value=g)
    rab.cell(row=gr, column=2, value=f"{R.STAGE_OF[g]}. {gname}")
    for col in range(1, 14):
        rab.cell(row=gr, column=col).fill = GROUP_FILL
        rab.cell(row=gr, column=col).font = BOLD
        rab.cell(row=gr, column=col).border = BOX
    r += 1
    first = r
    for (code, _, name, detail, qty, qu, frq, fu, cost, markup, note) in members:
        fixed = code in R.FIXED_PRICE
        vals = [code, f"{name}: {detail}", qty, qu, frq, fu, cost, f"=C{r}*E{r}*G{r}", "tetap" if fixed else markup,
                R.FIXED_PRICE[code] if fixed else f"=ROUND(G{r}*(1+I{r}),0)", f"=C{r}*E{r}*J{r}", f"=K{r}-H{r}", note]
        for col, v in enumerate(vals, start=1):
            c = rab.cell(row=r, column=col, value=v)
            c.border = BOX
            if col in (2, 13):
                c.alignment = WRAP
        for col in (3, 5, 7, 9) + ((10,) if fixed else ()):
            rab.cell(row=r, column=col).font = BLUE
        for col in (7, 8, 10, 11, 12):
            rab.cell(row=r, column=col).number_format = RP
        rab.cell(row=r, column=9).number_format = PCT
        rab_row[code] = r
        r += 1
    for col, L in ((8, "H"), (11, "K"), (12, "L")):
        c = rab.cell(row=gr, column=col, value=f"=SUM({L}{first}:{L}{r - 1})")
        c.number_format = RP
    group_rows[g] = gr

SUB = r + 1
gsum = lambda L: "=" + "+".join(f"{L}{group_rows[g]}" for g in R.GROUPS)
rows = [
    ("Subtotal", gsum("H"), gsum("K"), None),
    ("Management fee (harga, selisih ke kontrak) / fee Galih (biaya)", f"=ROUND(K{SUB + 2}*{A['galih']},0)",
     f"=K{SUB + 2}-K{SUB}", None),
    ("TOTAL", f"=H{SUB}+H{SUB + 1}", f"={A['kontrak']}", None),
]
for k, (label, h, j, _) in enumerate(rows):
    rr = SUB + k
    rab.cell(row=rr, column=7, value=label).font = BOLD
    if h:
        rab.cell(row=rr, column=8, value=h).number_format = RP
    if j:
        rab.cell(row=rr, column=11, value=j).number_format = RP
    for col in (8, 11):
        rab.cell(row=rr, column=col).font = BOLD
        if label == "TOTAL":
            rab.cell(row=rr, column=col).fill = KEY_FILL
COST = f"RAB!$H${SUB + 2}"
LINECOST = f"RAB!$H${SUB}"   # line costs only; Galih's 2% depends on the price
PRICE = f"RAB!$K${SUB + 2}"
SUBTOTAL = f"RAB!$K${SUB}"
widths(rab, [6, 58, 6, 8, 6, 9, 14, 14, 9, 15, 15, 15, 70])
rab.freeze_panes = "C5"

# ---------------------------------------------------------------- Margin
mg = wb.create_sheet("Margin")
title(mg, "MARGIN - draf awal (biaya + fee 10%) vs nilai kontrak Rp150jt (markup per baris + management fee sebagai selisih)",
      "Non-PKP: tidak ada PPN. PPh 23 dipotong BI dari nilai tagihan. Komisi dari profit kotor.")
header(mg, 4, ["Baris", "Draf awal (biaya + fee 10%)", "Proposal (harga di dokumen)", "Pembanding: markup tanpa fee"])
labels = ["NILAI AKHIR ke BI", "PPh 23 dipotong BI", "AFTER PAJAK", "Jumlah biaya", "AFTER COST (profit kotor)",
          "Komisi", "PROFIT NETT", "Margin nett terhadap harga", "Harga / biaya", "Status margin"]
for k, label in enumerate(labels):
    rr = 5 + k
    mg.cell(row=rr, column=1, value=label).border = BOX
    for col, price in ((2, f"={LINECOST}*(1+{A['fee']})"), (3, f"={PRICE}"), (4, f"={SUBTOTAL}")):
        L = get_column_letter(col)
        f = {
            0: price,
            1: f"={L}5*{A['pph23']}",
            2: f"={L}5-{L}6",
            3: f"={LINECOST}+ROUND({L}5*{A['galih']},0)",
            4: f"={L}7-{L}8",
            5: f"=MAX(0,{L}9*{A['komisi']})",
            6: f"={L}9-{L}10",
            7: f"={L}11/{L}5",
            8: f"={L}5/{L}8",
            9: f'=IF({L}12>={A["m_target"]},"Capai target",IF({L}12>={A["m_floor"]},"Di atas batas bawah","DI BAWAH BATAS BAWAH"))',
        }[k]
        c = mg.cell(row=rr, column=col, value=f)
        c.border = BOX
        c.number_format = PCT if k == 7 else TIMES if k == 8 else RP
    if label.startswith(("NILAI", "AFTER", "PROFIT", "Margin")):
        for col in (1, 2, 3, 4):
            mg.cell(row=rr, column=col).font = BOLD
    if label.startswith(("PROFIT", "Margin", "Status")):
        for col in (1, 2, 3, 4):
            mg.cell(row=rr, column=col).fill = KEY_FILL
mg["B12"].fill = RED_FILL

q0 = 17
mg.cell(row=q0, column=1, value="HARGA YANG DIBUTUHKAN UNTUK MARGIN NETT TERTENTU (biaya tetap)").font = BOLD
header(mg, q0 + 1, ["Margin nett", "Harga ke BI", "Profit nett", "Harga / biaya"])
for i, m in enumerate([0.064, 0.20, 0.26, 0.319, 0.354, 0.419]):
    rr = q0 + 2 + i
    mg.cell(row=rr, column=1, value=m).number_format = PCT
    mg.cell(row=rr, column=2, value=f"=(1-{A['komisi']})*{LINECOST}/((1-{A['pph23']}-{A['galih']})*(1-{A['komisi']})-A{rr})").number_format = RP
    mg.cell(row=rr, column=3, value=f"=A{rr}*B{rr}").number_format = RP
    mg.cell(row=rr, column=4, value=f"=B{rr}/({LINECOST}+B{rr}*{A['galih']})").number_format = TIMES
    for col in range(1, 5):
        mg.cell(row=rr, column=col).border = BOX
n0 = q0 + 10
notes = [
    "CATATAN (revisi 5, 4 Des 2026: nilai kontrak disepakati Rp150jt, Ribka Lemuel ditambahkan sebagai narasumber pendamping Sesi 7)",
    "R5. Kontrak Rp150jt. Baris dihargai dengan markup arahan Galih, management fee = selisih ke Rp150jt. Kunci harga C1-C4 dan D4 dilepas. Ribka (narasumber pendamping, lead topik tetap Danton): honor Rp3,5jt (C5), transportasi lokal Rp500rb (D4), tiket maks Rp4jt (D2, kini 7 orang). Termin 1 tetap Rp21.516.000.",
    "00. Biaya termasuk management fee Galih 2% dari nilai kontrak (Rp3jt), dibayar setelah Termin 2. Biaya internal, tidak tampil di proposal.",
    "0. Tahap 1 (P1-P7, Rp21,5jt termasuk fee) sudah disepakati dengan DPU. Biaya tim Tahap 1 sementara Rp0 (Galih 1 Des), jadi margin naik. Jika tim dibayar tambahan, isi kolom Biaya satuan baris P.",
    "1. Draf melewatkan 4 biaya nyata: desain sesi (A3), bahan diskusi (A4), koordinator proyek Rp3jt (D3, tarif PM yang benar-benar dibayar) dan transport lokal (D4). Biaya naik Rp8,1jt.",
    "2. Fasilitasi (A2) dan laporan (B1) dihargai dengan patokan, bukan biaya + markup: A2 = 3 sesi x pagu SBM moderator Rp700rb per hari, B1 = Rp2,25jt per dokumen (pagu modul Rp5jt).",
    "3. Narasumber, tiket, pulsa dan uang harian tetap memakai markup arahan Galih (30%, 40-50%, 10%, 20%). Danton (C2 + C3, harga Rp19,5jt untuk biaya Rp15jt) adalah porsi narasumber terbesar. BI hanya melihat subtotal per komponen.",
    "4. Total Rp150jt melewati Rp100jt, batas pengadaan langsung jasa konsultansi di Perpres 12/2021. Aturan BI bisa berbeda: tanyakan metode pengadaan ke DPU. Tetap satu kontrak dengan dua termin, jangan dipecah jadi dua kontrak.",
    "5. Biaya tetap TJ sekitar Rp17jt per bulan, Rp21jt jika sewa, akuntan dan BPJS ikut dihitung (ExpenditureAnalysis). Tim inti terpakai sekitar 3 minggu di Desember, jadi proyek ini menanggung sekitar Rp15jt biaya tetap.",
    "6. Kas: Termin 1 (Rp21,5jt) setelah laporan sintesis 9 Des menutup sebagian besar talangan tiket (Rp28jt, 7 orang). Termin 2 (Rp128,5jt) setelah laporan akhir.",
    "7. Hotel dan konsumsi diasumsikan dari panitia BI. Jika tidak, biaya naik sekitar Rp1,5-2jt per kamar per malam.",
]
for k, t in enumerate(notes):
    c = mg.cell(row=n0 + k, column=1, value=t)
    c.font = BOLD if k == 0 else Font(name="Calibri")
widths(mg, [42, 28, 28, 28])

# ---------------------------------------------------------------- Koreksi draf
kd = wb.create_sheet("Koreksi Draf")
title(kd, "KOREKSI ATAS DRAF RAB '[RAB] Teman Journey x Bank Indonesia 10-12 Desember.xlsx' (sheet 10-12 Des)")
header(kd, 3, ["Sel", "Masalah", "Dampak", "Perbaikan di file ini"])
issues = [
    ("H17 (I8 dan I13)", "Uang harian D1 (H14) dihitung dua kali: I8 = SUM(H10:H14) dan I13 = H14 + H15, lalu TOTAL = I2 + I8 + I13.",
     "TOTAL lebih Rp2.250.000 (Rp50,75jt, seharusnya Rp48,5jt). Grand total ikut lebih Rp2.475.000.", "Setiap baris dijumlah sekali per grup."),
    ("H10, H11", "Diketik manual Rp4.000.000, padahal rumus Qty x Frq x Harga = 1 x 3 JP x Rp1jt = Rp3.000.000.",
     "Satuan 3 JP x Rp1jt tidak cocok jika BI mengecek.", "Ditulis 1 orang x 1 kegiatan. Danton kini Rp12,5jt (30 Nov), dipisah jadi C2 honor Rp7,5jt + C3 kerangka pesan Rp5jt (1 Des). SoW Sesi 7 masih Rp4jt dan perlu diperbarui."),
    ("B15", "Tiket pesawat tidak punya kode dan masuk grup D (Teman Journey) padahal 3 dari 6 tiket untuk narasumber.",
     "Rincian kurang jelas bagi BI.", "Kode D2 dengan keterangan 3 tim + 3 narasumber."),
    ("J2, J8", "Kolom % memakai H17 yang sudah salah.", "Persentase tidak tepat.", "Dihapus. Porsi biaya dilihat di sheet RAB."),
    ("Sheet Research", "Versi lama tanpa tiket pesawat (TOTAL I2 + I8).", "-", "Tidak dipakai."),
    ("Margin", "Tidak ada perhitungan PPh 23, komisi, dan margin nett.", "Margin nett sebenarnya sekitar 6%.", "Sheet Margin."),
    ("(tidak ada)", "Biaya nyata yang tidak tercantum: persiapan tim, bahan diskusi, koordinator proyek, transport lokal (SoW: ditanggung penyelenggara).",
     "Biaya Rp8,1jt tidak tertagih.", "Baris A3, A4, D3, D4."),
]
for k, row in enumerate(issues):
    for col, v in enumerate(row, start=1):
        c = kd.cell(row=4 + k, column=col, value=v)
        c.alignment, c.border = WRAP, BOX
widths(kd, [18, 60, 50, 45])

# ---------------------------------------------------------------- SDM internal
sdm = wb.create_sheet("SDM Internal")
title(sdm, "PEMBAYARAN KE TIM INTI TEMAN JOURNEY (dari blok 'SDM INTERNAL' di draf)")
header(sdm, 3, ["Nama", "Pulsa (A1)", "Honor fasilitator (A2)", "Pengolahan laporan (B1)", "Uang harian (D1)", "Total"])
for k, (name, share) in enumerate(R.TEAM_PAYOUT.items()):
    rr = 4 + k
    vals = [name, f"=RAB!G{rab_row['A1']}*RAB!E{rab_row['A1']}", f"=RAB!G{rab_row['A2']}*RAB!E{rab_row['A2']}", share,
            f"=RAB!G{rab_row['D1']}*RAB!E{rab_row['D1']}", f"=SUM(B{rr}:E{rr})"]
    for col, v in enumerate(vals, start=1):
        c = sdm.cell(row=rr, column=col, value=v)
        c.border = BOX
        if col > 1:
            c.number_format = RP
    sdm.cell(row=rr, column=4).font = BLUE
rr = 4 + len(R.TEAM_PAYOUT)
sdm.cell(row=rr, column=1, value="Cek: jumlah B1 = biaya paket").font = BOLD
sdm.cell(row=rr, column=4, value=f'=IF(SUM(D4:D{rr - 1})=RAB!H{rab_row["B1"]},"OK","TIDAK COCOK")')
widths(sdm, [16, 14, 20, 22, 16, 14])

# ---------------------------------------------------------------- RAB untuk BI
bi = wb.create_sheet("RAB untuk BI")
title(bi, "RAB DETAIL UNTUK BI (harga saja, tanpa biaya internal). Kirim hanya bila BI meminta rincian.", "Proposal menampilkan 3 komponen. Lihat sheet Pemetaan Proposal.")
header(bi, 3, ["Kode", "Komponen", "Volume", "Harga satuan", "Jumlah"])
rr = 4
for g, gname in R.GROUPS.items():
    bi.cell(row=rr, column=1, value=g)
    bi.cell(row=rr, column=2, value=f"{R.STAGE_OF[g]}. {gname}")
    for col in range(1, 6):
        bi.cell(row=rr, column=col).fill = GROUP_FILL
        bi.cell(row=rr, column=col).font = BOLD
    rr += 1
    for l in [l for l in R.LINES if l[1] == g]:
        code, _, name, detail, qty, qu, frq, fu, cost, markup, note = l
        src = rab_row[code]
        bi.cell(row=rr, column=1, value=code)
        bi.cell(row=rr, column=2, value=f"{name}: {detail}").alignment = WRAP
        bi.cell(row=rr, column=3, value=f"{qty} {qu} x {frq} {fu}")
        bi.cell(row=rr, column=4, value=f"=RAB!J{src}").number_format = RP
        bi.cell(row=rr, column=5, value=f"=RAB!K{src}").number_format = RP
        rr += 1
for label, f in (("Subtotal", f"=RAB!K{SUB}"), ("Biaya manajemen dan koordinasi", f"=RAB!K{SUB + 1}"), ("TOTAL", f"={PRICE}")):
    rr += 0
    bi.cell(row=rr, column=4, value=label).font = BOLD
    c = bi.cell(row=rr, column=5, value=f)
    c.number_format, c.font = RP, BOLD
    rr += 1
rr += 1
for name, when, amount in R.instalments():
    bi.cell(row=rr, column=2, value=f"{name}: {when}")
    bi.cell(row=rr, column=5, value=amount).number_format = RP
    rr += 1
widths(bi, [6, 70, 20, 15, 15])

# ---------------------------------------------------------------- Pemetaan Proposal
pm = wb.create_sheet("Pemetaan Proposal")
title(pm, "PEMETAAN RAB KE 3 KOMPONEN DI PROPOSAL (Galih 1 Des 2026)",
      "Biaya sesi dan uang harian dibagi rata 11 dan 12 Des. Koordinator proyek dan management fee = tactical project management, "
      "dibagi sebanding besar kedua hari. Perjalanan saja yang masuk operasional.")
names = {k: t for k, t, _ in R.COMPONENTS}
header(pm, 4, ["Kode", "Item RAB", "Komponen di proposal", "Nilai"])
rr = 5
for code, name, comp, amt in R.proposal_allocation():
    pm.cell(row=rr, column=1, value=code)
    pm.cell(row=rr, column=2, value=name).alignment = WRAP
    pm.cell(row=rr, column=3, value=names[comp]).alignment = WRAP
    pm.cell(row=rr, column=4, value=amt).number_format = RP
    for col in range(1, 5):
        pm.cell(row=rr, column=col).border = BOX
    rr += 1
last = rr - 1
rr += 1
header(pm, rr, ["", "Komponen", "", "Subtotal di proposal"])
rr += 1
first_sum = rr
for key, t, _ in R.COMPONENTS:
    pm.cell(row=rr, column=2, value=t).alignment = WRAP
    c = pm.cell(row=rr, column=4, value=f'=SUMIF($C$5:$C${last},B{rr},$D$5:$D${last})')
    c.number_format, c.font = RP, BOLD
    rr += 1
pm.cell(row=rr, column=2, value="TOTAL").font = BOLD
c = pm.cell(row=rr, column=4, value=f"=SUM(D{first_sum}:D{rr - 1})")
c.number_format, c.font = RP, BOLD
pm.cell(row=rr + 1, column=2, value="Cek: sama dengan harga kontrak").font = BOLD
pm.cell(row=rr + 1, column=4, value=f'=IF(D{rr}={PRICE},"OK","TIDAK COCOK")')
widths(pm, [7, 50, 55, 18])

wb.save(OUT)
print("saved", OUT)

if "--recalc" in sys.argv and sys.platform == "win32":
    import recalc
    recalc.recalc(OUT)
elif "--recalc" in sys.argv:
    # Let Excel compute and cache every formula, so other tools (and build_proposal checks) can read values.
    subprocess.run(["osascript", "-e", f'''
with timeout of 300 seconds
tell application "Microsoft Excel"
  set wbk to open workbook workbook file name (POSIX file "{OUT}" as string)
  calculate
  save wbk
  close wbk saving no
end tell
end timeout'''], check=True)
    print("recalculated in Excel")
