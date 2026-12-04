"""Builds the team RAB (updated version of "[RAB] Teman Journey x Bank Indonesia 10-12 Desember.xlsx").

Run:  python build_rab_tim.py [--recalc]
Same layout as the draft (KODE, KOMPONEN, QTY, UNIT, FRQ, UNIT ...), with two blocks side by side:
  BIAYA         = what Teman Journey pays out (cost stays cost)
  HARGA KE BI   = cost x (1 + margin), plus the 10% management fee
Sheets:
  RAB                 cost vs price per line, margin per line (stage 1 pre-event, stage 2 event, stage 3 report)
  Pembayaran Keluar   every transfer TJ must make: payee, gross, tax withheld, net, due date, status
  Uang Masuk & Sisa   invoice to BI -> cash received -> minus payouts -> what TJ keeps
  Rekap Penerima      total per person or vendor
Lines, margins and payees come from rab_data.py, the same source as the proposal.
"""
import subprocess
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

import rab_data as R

OUT = Path(__file__).resolve().parent.parent / "[RAB] Teman Journey x Bank Indonesia 1-23 Desember - Rev 5.xlsx"

RP = '"Rp"#,##0;[Red]-"Rp"#,##0'
PCT = "0%"
F = "Calibri"
BLUE = Font(name=F, color="0000FF")
BOLD = Font(name=F, bold=True)
WB = Font(name=F, bold=True, color="FFFFFF")
NAVY = PatternFill("solid", fgColor="104A70")
COST_BAND = PatternFill("solid", fgColor="C8553D")     # terracotta = money out
PRICE_BAND = PatternFill("solid", fgColor="2E7D5B")    # green = money in
COST_TINT = PatternFill("solid", fgColor="FBE9E4")
PRICE_TINT = PatternFill("solid", fgColor="E6F2EC")
SAND = PatternFill("solid", fgColor="F6E3B6")
KEY = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="B7BFCF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def cell(ws, r, c, v=None, *, font=None, fill=None, fmt=None, align=None, border=True):
    x = ws.cell(row=r, column=c, value=v)
    if font:
        x.font = font
    if fill:
        x.fill = fill
    if fmt:
        x.number_format = fmt
    if align:
        x.alignment = align
    if border:
        x.border = BOX
    return x


def widths(ws, ws_widths):
    for i, w in enumerate(ws_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def title(ws, text, sub):
    ws["A1"] = text
    ws["A1"].font = Font(name=F, bold=True, size=14, color="104A70")
    ws["A2"] = sub
    ws["A2"].font = Font(name=F, italic=True, color="6B7A99")


L = {l[0]: l for l in R.LINES}
payees_by_code = {}
for p in R.PAYOUTS:
    payees_by_code.setdefault(p[1], [])
    if p[0] not in payees_by_code[p[1]]:
        payees_by_code[p[1]].append(p[0])

wb = Workbook()

# ================================================================= RAB 10-12 Des
ws = wb.active
ws.title = "RAB"
title(ws, "RAB Teman Journey x Bank Indonesia: Desain Program CBP Rupiah 2027 (pra-kegiatan 1-9 Des, Bali 10-12 Des 2026), Rev 5 (kontrak Rp150jt)",
      "Kiri (merah) = BIAYA yang dibayar Teman Journey. Kanan (hijau) = HARGA KE BI setelah margin. Sel biru = input. "
      "Angka ke BI = kolom hijau saja. Total ke BI = nilai kontrak yang disepakati (sel biru), management fee = selisihnya.")
# band row
cell(ws, 4, 1, "", fill=NAVY)
ws.merge_cells("A4:G4")
cell(ws, 4, 1, "KOMPONEN", font=WB, fill=NAVY, align=CENTER)
ws.merge_cells("H4:I4")
cell(ws, 4, 8, "BIAYA (dibayar Teman Journey)", font=WB, fill=COST_BAND, align=CENTER)
ws.merge_cells("J4:M4")
cell(ws, 4, 10, "HARGA KE BI (setelah margin)", font=WB, fill=PRICE_BAND, align=CENTER)
ws.merge_cells("N4:O4")
cell(ws, 4, 14, "PENELUSURAN", font=WB, fill=NAVY, align=CENTER)
HDR = ["KODE", "KOMPONEN", "KETERANGAN", "QTY", "UNIT", "FRQ", "UNIT", "HARGA SATUAN", "JUMLAH BIAYA",
       "MARGIN %", "HARGA SATUAN", "JUMLAH HARGA", "MARGIN (Rp)", "DIBAYAR KE", "DASAR / CATATAN"]
for c, h in enumerate(HDR, start=1):
    fill = COST_BAND if c in (8, 9) else PRICE_BAND if 10 <= c <= 13 else NAVY
    cell(ws, 5, c, h, font=WB, fill=fill, align=CENTER)

r = 6
line_row, group_rows = {}, []
for g, gname in R.GROUPS.items():
    gr = r
    group_rows.append(gr)
    for c in range(1, 16):
        cell(ws, gr, c, fill=SAND, font=BOLD)
    ws.cell(row=gr, column=1, value=g)
    ws.cell(row=gr, column=2, value=f"{R.STAGE_OF[g]}. {gname}")
    r += 1
    first = r
    for l in [l for l in R.LINES if l[1] == g]:
        code, _, name, detail, qty, qu, frq, fu, cost, markup, note = l
        cell(ws, r, 1, code, align=CENTER)
        cell(ws, r, 2, name, align=WRAP)
        cell(ws, r, 3, detail, align=WRAP)
        cell(ws, r, 4, qty, font=BLUE, align=CENTER)
        cell(ws, r, 5, qu, align=CENTER)
        cell(ws, r, 6, frq, font=BLUE, align=CENTER)
        cell(ws, r, 7, fu, align=CENTER)
        cell(ws, r, 8, cost, font=BLUE, fill=COST_TINT, fmt=RP)
        cell(ws, r, 9, f"=D{r}*F{r}*H{r}", fill=COST_TINT, fmt=RP)
        if code in R.FIXED_PRICE:   # no cost yet, so the price is a fixed input
            cell(ws, r, 10, "tetap", fill=PRICE_TINT, align=CENTER)
            cell(ws, r, 11, R.FIXED_PRICE[code], font=BLUE, fill=PRICE_TINT, fmt=RP)
        else:
            cell(ws, r, 10, markup, font=BLUE, fill=PRICE_TINT, fmt=PCT, align=CENTER)
            cell(ws, r, 11, f"=ROUND(H{r}*(1+J{r}),0)", fill=PRICE_TINT, fmt=RP)
        cell(ws, r, 12, f"=D{r}*F{r}*K{r}", fill=PRICE_TINT, fmt=RP)
        cell(ws, r, 13, f"=L{r}-I{r}", fill=PRICE_TINT, fmt=RP)
        cell(ws, r, 14, ", ".join(payees_by_code.get(code, [])) or "Tim inti (termasuk honor yang disepakati)", align=WRAP)
        cell(ws, r, 15, note, align=WRAP)
        line_row[code] = r
        r += 1
    for c, col in ((9, "I"), (12, "L"), (13, "M")):
        ws.cell(row=gr, column=c, value=f"=SUM({col}{first}:{col}{r - 1})").number_format = RP

SUB = r + 1
gsum = lambda col: "=" + "+".join(f"{col}{g}" for g in group_rows)
cell(ws, SUB, 8, "SUBTOTAL", font=BOLD)
cell(ws, SUB, 9, gsum("I"), font=BOLD, fill=COST_TINT, fmt=RP)
cell(ws, SUB, 11, "SUBTOTAL", font=BOLD)
cell(ws, SUB, 12, gsum("L"), font=BOLD, fill=PRICE_TINT, fmt=RP)
cell(ws, SUB, 13, gsum("M"), font=BOLD, fill=PRICE_TINT, fmt=RP)
cell(ws, SUB + 1, 8, f"Management fee Galih {R.GALIH_FEE:.0%} dari nilai kontrak (internal)", align=WRAP)
cell(ws, SUB + 1, 9, f"=ROUND(L{SUB + 2}*{R.GALIH_FEE},0)", fill=COST_TINT, fmt=RP)
cell(ws, SUB + 1, 10, f"=L{SUB + 1}/L{SUB}", fill=PRICE_TINT, fmt="0.0%", align=CENTER)
cell(ws, SUB + 1, 11, "Management fee (selisih ke nilai kontrak)", font=BOLD, align=WRAP)
cell(ws, SUB + 1, 12, f"=L{SUB + 2}-L{SUB}", fill=PRICE_TINT, fmt=RP)
cell(ws, SUB + 1, 13, f"=L{SUB + 1}-I{SUB + 1}", fill=PRICE_TINT, fmt=RP)
cell(ws, SUB + 2, 8, "TOTAL BIAYA", font=WB, fill=COST_BAND)
cell(ws, SUB + 2, 9, f"=I{SUB}+I{SUB + 1}", font=WB, fill=COST_BAND, fmt=RP)
cell(ws, SUB + 2, 11, "TOTAL KE BI (kontrak)", font=WB, fill=PRICE_BAND)
cell(ws, SUB + 2, 12, R.CONTRACT_PRICE, font=Font(name=F, bold=True, color="FFFF00"), fill=PRICE_BAND, fmt=RP)
cell(ws, SUB + 2, 13, f"=L{SUB + 2}-I{SUB + 2}", font=WB, fill=PRICE_BAND, fmt=RP)
COST = f"'RAB'!$I${SUB + 2}"
line_row["FEE"] = SUB + 1   # Galih's 2% sits on the fee row, column I
ws.cell(row=SUB + 1, column=14, value="Galih").border = BOX
PRICE = f"'RAB'!$L${SUB + 2}"
cell(ws, SUB + 3, 11, "Selisih harga - biaya", border=False)
cell(ws, SUB + 3, 13, f"=M{SUB + 2}/L{SUB + 2}", fmt="0.0%", border=False)
ws.cell(row=SUB + 4, column=11, value="(sebelum PPh 23 dan komisi, lihat sheet Uang Masuk & Sisa)").font = Font(name=F, italic=True, color="6B7A99")
widths(ws, [6, 34, 40, 5, 8, 5, 9, 14, 15, 9, 14, 15, 14, 26, 60])
ws.freeze_panes = "D6"
ws.row_dimensions[5].height = 30

# ================================================================= Pembayaran Keluar
pk = wb.create_sheet("Pembayaran Keluar")
title(pk, "PEMBAYARAN KELUAR: semua transfer yang harus dilakukan Teman Journey",
      "Bruto = biaya di RAB. PPh dipotong TJ lalu disetor ke negara, jadi biaya TJ tetap = bruto. Neto = yang ditransfer. "
      "Isi kolom Status dan Tanggal bayar saat transfer.")
H2 = ["No", "Penerima", "Kode", "Komponen", "Bruto (biaya)", "Tarif PPh", "PPh dipotong", "Neto ditransfer",
      "Jatuh tempo", "Status", "Tanggal bayar", "Catatan"]
for c, h in enumerate(H2, start=1):
    cell(pk, 4, c, h, font=WB, fill=COST_BAND, align=CENTER)
dv = DataValidation(type="list", formula1='"Belum,Dijadwalkan,Sudah dibayar"', allow_blank=True)
pk.add_data_validation(dv)
r0 = 5
for i, (payee, code, spec, pph, due, note) in enumerate(R.PAYOUTS):
    rr = r0 + i
    src = line_row[code]
    gross = (f"='RAB'!H{src}*'RAB'!F{src}" if spec == "unit"
             else f"='RAB'!I{src}" if spec == "line" else spec)
    cell(pk, rr, 1, i + 1, align=CENTER)
    cell(pk, rr, 2, payee)
    cell(pk, rr, 3, code, align=CENTER)
    cell(pk, rr, 4, L[code][2] if code in L else "Management fee Galih (2% nilai kontrak)", align=WRAP)
    cell(pk, rr, 5, gross, fmt=RP, font=BLUE if isinstance(spec, int) else None)
    cell(pk, rr, 6, pph, font=BLUE, fmt="0.0%", align=CENTER)
    cell(pk, rr, 7, f"=ROUND(E{rr}*F{rr},0)", fmt=RP)
    cell(pk, rr, 8, f"=E{rr}-G{rr}", fmt=RP)
    cell(pk, rr, 9, due, align=WRAP)
    cell(pk, rr, 10, "Belum", font=BLUE, align=CENTER)
    dv.add(pk.cell(row=rr, column=10))
    cell(pk, rr, 11, None, font=BLUE)
    cell(pk, rr, 12, note, align=WRAP)
last = r0 + len(R.PAYOUTS) - 1
T = last + 1
cell(pk, T, 4, "TOTAL", font=WB, fill=COST_BAND)
for c, col in ((5, "E"), (7, "G"), (8, "H")):
    cell(pk, T, c, f"=SUM({col}{r0}:{col}{last})", font=WB, fill=COST_BAND, fmt=RP)
cell(pk, T + 1, 4, "Cek: total bruto = TOTAL BIAYA di RAB", font=BOLD)
cell(pk, T + 1, 5, f'=IF(E{T}={COST},"OK","TIDAK COCOK")', font=BOLD)
cell(pk, T + 2, 4, "Sudah dibayar (neto)")
cell(pk, T + 2, 8, f'=SUMIF(J{r0}:J{last},"Sudah dibayar",H{r0}:H{last})', fmt=RP)
cell(pk, T + 3, 4, "Sisa yang belum dibayar (neto)")
cell(pk, T + 3, 8, f"=H{T}-H{T + 2}", fmt=RP, font=BOLD, fill=KEY)
pk.conditional_formatting.add(f"J{r0}:J{last}", CellIsRule(operator="equal", formula=['"Sudah dibayar"'],
                                                           fill=PatternFill("solid", fgColor="C6EFCE")))
# per-line check
c0 = T + 5
cell(pk, c0, 2, "Cek per kode: jumlah bruto di sheet ini = jumlah biaya di RAB", font=BOLD, border=False)
for c, h in enumerate(["Kode", "Bruto di sini", "Biaya di RAB", "Cek"], start=3):
    cell(pk, c0 + 1, c, h, font=WB, fill=NAVY)
for k, code in enumerate(list(L) + ["FEE"]):
    rr = c0 + 2 + k
    cell(pk, rr, 3, code, align=CENTER)
    cell(pk, rr, 4, f'=SUMIF(C{r0}:C{last},C{rr},E{r0}:E{last})', fmt=RP)
    cell(pk, rr, 5, f"='RAB'!I{line_row[code]}", fmt=RP)
    cell(pk, rr, 6, f'=IF(D{rr}=E{rr},"OK","TIDAK COCOK")')
widths(pk, [5, 30, 7, 36, 15, 9, 13, 15, 20, 14, 13, 50])
pk.freeze_panes = "C5"

# ================================================================= Uang Masuk & Sisa
um = wb.create_sheet("Uang Masuk & Sisa")
title(um, "UANG MASUK DAN YANG TERSISA UNTUK TEMAN JOURNEY",
      "Non-PKP: tidak ada PPN. BI memotong PPh 23 dari nilai tagihan. Tanpa komisi (proyek langsung).")
cell(um, 4, 1, "Langkah", font=WB, fill=NAVY)
cell(um, 4, 2, "Rumus", font=WB, fill=NAVY)
cell(um, 4, 3, "Nilai", font=WB, fill=NAVY)
cell(um, 4, 4, "Catatan", font=WB, fill=NAVY)
FLOW = [
    ("1. Tagihan ke BI", "TOTAL KE BI", f"={PRICE}", "Angka di proposal", PRICE_TINT),
    ("2. PPh 23 dipotong BI", "1 x tarif", f"=C5*{R.PPH23}", f"Tarif {R.PPH23:.0%}. Minta bukti potong dari BI", None),
    ("3. Uang yang diterima TJ", "1 - 2", "=C5-C6", "Masuk rekening", PRICE_TINT),
    ("4. Total pembayaran keluar (bruto)", "Sheet Pembayaran Keluar", f"='Pembayaran Keluar'!E{T}",
     "Termasuk PPh 21 yang disetor TJ atas nama penerima", COST_TINT),
    ("5. Profit kotor", "3 - 4", "=C7-C8", "", None),
    ("6. Komisi", "5 x tarif", f"=MAX(0,C9*{R.KOMISI})", "Tidak ada komisi: proyek ditangani langsung (1 Des 2026)" if R.KOMISI == 0 else f"Tarif {R.KOMISI:.0%} dari profit kotor", COST_TINT),
    ("7. PROFIT NETT TEMAN JOURNEY", "5 - 6", "=C9-C10", "Yang benar-benar tersisa untuk perusahaan", KEY),
    ("Margin nett terhadap tagihan", "7 / 1", "=C11/C5", f"Target {R.MARGIN_TARGET:.0%} (model v15)", KEY),
]
for k, (a, b, f, d, fill) in enumerate(FLOW):
    rr = 5 + k
    cell(um, rr, 1, a, font=BOLD if a[0] in "137" or a.startswith("Margin") else None, fill=fill)
    cell(um, rr, 2, b)
    cell(um, rr, 3, f, fmt="0.0%" if a.startswith("Margin") else RP, font=BOLD if a.startswith(("7", "Margin")) else None,
         fill=fill)
    cell(um, rr, 4, d, align=WRAP)
cell(um, 14, 1, "TERMIN PEMBAYARAN DARI BI", font=BOLD, border=False)
for k, (name, when, amount) in enumerate(R.instalments()):
    rr = 15 + k
    cell(um, rr, 1, name, font=BOLD, fill=PRICE_TINT)
    cell(um, rr, 2, when, align=WRAP)
    cell(um, rr, 3, amount, fmt=RP, fill=PRICE_TINT)
    cell(um, rr, 4, "Tetap seperti rev 4 (lingkup Tahap 1 tidak berubah)" if k == 0 else "Sisa nilai kontrak (Tahap 2 dan 3)", align=WRAP)
cell(um, 17, 2, "Cek: jumlah termin = tagihan")
cell(um, 17, 3, '=IF(C15+C16=C5,"OK","TIDAK COCOK")', font=BOLD)
cell(um, 19, 1, "KAS SEMENTARA (talangan)", font=BOLD, border=False)
cell(um, 20, 1, "Dibayar sebelum Termin 1 masuk: tiket, uang harian, bahan, transport, platform FGD", align=WRAP)
cell(um, 20, 3, "=" + "+".join(f"'RAB'!I{line_row[c]}" for c in ("D2", "D1", "A4", "D4", "P7")), fmt=RP, font=BOLD, fill=KEY)
cell(um, 20, 4, "Uang TJ yang keluar lebih dulu. Termin 1 (setelah 9 Des) menutup sebagian besar.", align=WRAP)
widths(um, [44, 24, 18, 60])

# ================================================================= Rekap Penerima
rk = wb.create_sheet("Rekap Penerima")
title(rk, "REKAP PER PENERIMA", "Jumlah semua komponen per orang atau vendor (dari sheet Pembayaran Keluar).")
for c, h in enumerate(["Penerima", "Bruto", "PPh dipotong", "Neto ditransfer"], start=1):
    cell(rk, 4, c, h, font=WB, fill=COST_BAND)
names = list(dict.fromkeys(p[0] for p in R.PAYOUTS))
for k, n in enumerate(names):
    rr = 5 + k
    cell(rk, rr, 1, n)
    for c, col in ((2, "E"), (3, "G"), (4, "H")):
        cell(rk, rr, c, f"=SUMIF('Pembayaran Keluar'!B{r0}:B{last},A{rr},'Pembayaran Keluar'!{col}{r0}:{col}{last})", fmt=RP)
rr = 5 + len(names)
cell(rk, rr, 1, "TOTAL", font=WB, fill=COST_BAND)
for c, col in ((2, "B"), (3, "C"), (4, "D")):
    cell(rk, rr, c, f"=SUM({col}5:{col}{rr - 1})", font=WB, fill=COST_BAND, fmt=RP)
widths(rk, [38, 16, 16, 18])

wb.save(OUT)
print("saved", OUT)

if "--recalc" in sys.argv and sys.platform == "win32":
    import recalc
    recalc.recalc(OUT)
elif "--recalc" in sys.argv:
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
