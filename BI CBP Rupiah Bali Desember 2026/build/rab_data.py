"""One source of truth for the CBP Rupiah 2027 design-program RAB (Bali, 10-12 Desember 2026).

build_rab.py writes these lines into the Excel workbook as formulas, and build_proposal.py reads the
client prices from here, so the workbook and the proposal can never show different numbers.

Two numbers per line:
  cost  = what Teman Journey pays out (team honoraria, narasumber fees, tickets). From the draft RAB
          "[RAB] Teman Journey x Bank Indonesia 10-12 Desember.xlsx" and the three narasumber SoWs.
  price = cost x (1 + markup) per line, plus the 10% management fee on the subtotal.
"""

# Tax and commission assumptions (same basis as the BI Jampurnas and BI Fit and Proper RABs).
PKP = False            # Teman Journey is Non-PKP, so no PPN is charged
PPH23 = 0.02           # PPh 23 withheld by BI, treated as a cost (conservative)
KOMISI = 0.0           # no commission: TJ handles this project directly (Galih 1 Des 2026). Was 10%.
MGMT_FEE = 0.10        # management fee rate of the draft RAB; now only used for the draft comparison
CONTRACT_PRICE = 150_000_000   # price agreed with BI (Galih 4 Des 2026). The management fee is the balancing figure:
                               # fee = contract price - line prices, so the RAB always adds up to the agreed price.
TERMIN_1 = 21_516_000  # stage 1 instalment, unchanged from rev 4 (stage 1 scope did not change). Termin 2 is the rest.
GALIH_FEE = 0.02       # internal cost: 2% of the contract value paid to Galih as management fee (Galih 1 Des 2026).
                       # Cost side only, never shown to BI.
MARGIN_FLOOR, MARGIN_TARGET = 0.20, 0.26   # 26% = net margin in the TJ 2027 model v15

# (code, group, component as written for BI, detail line, qty, qty unit, frq, frq unit, cost/unit, markup on cost, note)
# Markups set by Galih 30 Nov 2026: branding expert 30% on his asking price, other speakers and own team 40-50%,
# tickets and pulsa a careful small markup.
GROUPS = {   # ordered by stage: P = stage 1, A/C/D = stage 2, B = stage 3
    "P": "Pra-kegiatan: Survei dan FGD KPwDN",
    "A": "Persiapan dan Fasilitasi Diskusi Panel",
    "C": "Narasumber Diskusi Tenaga Ahli",
    "D": "Perjalanan, Logistik, dan Koordinasi",
    "B": "Pengolahan dan Pelaporan Hasil",
}
# Revision 4 (1 Des 2026): the survey to 46 KPwDN and the online FGD with 6 KPwDN (3-4 Des) were already agreed with
# DPU, so they are priced as stage 1. Billed in two instalments: stage 1 after the synthesis report, the rest after the
# final report.
STAGES = [
    ("Tahap 1", "Pra-kegiatan", "1-9 Desember 2026", ["P"]),
    ("Tahap 2", "Pelaksanaan", "11-12 Desember 2026", ["A", "C", "D"]),
    ("Tahap 3", "Pelaporan", "13-23 Desember 2026", ["B"]),
]
STAGE_OF = {g: st[0] for st in STAGES for g in st[3]}
# Revision 3 (30 Nov 2026, "is this fair for us?"): adds four real costs the draft left out (A3 session design,
# A4 materials, D3 project coordinator, D4 local transport) and prices facilitation and reporting by market and SBM
# anchors instead of cost-plus. Narasumber, tickets, pulsa and per diem keep the markups Galih set.
LINES = [
    # ---- stage 1. Team work here adds no cost for now (Galih 1 Des: covered by the team pay agreed at Rp98jt),
    # so these lines carry a fixed price instead of a markup (see FIXED_PRICE).
    ("P1", "P", "Desain instrumen survei refleksi dan evaluasi implementasi", "Kuesioner untuk 46 KPwDN dan pendampingan pengisian",
     1, "paket", 1, "kali", 0, None,
     "Pekerjaan tim. Tanpa biaya tambahan untuk sementara (Galih 1 Des). Harga Rp3jt."),
    ("P2", "P", "Pengolahan dan analisis data survei", "Rekap dan pemetaan temuan 46 KPwDN per wilayah",
     1, "paket", 1, "kali", 0, None,
     "Pekerjaan tim. Tanpa biaya tambahan untuk sementara. Harga Rp4,5jt (Rp100rb per KPwDN)."),
    ("P3", "P", "Fasilitasi FGD daring KPwDN", "3 KPwDN optimal dan 3 KPwDN yang perlu lebih optimal, 3-4 Des",
     2, "orang", 2, "sesi", 0, None,
     "Pekerjaan tim. Tanpa biaya tambahan untuk sementara. Harga Rp1,05jt per fasilitator per sesi = 1,5 x pagu SBM "
     "moderator Rp700rb (termasuk persiapan panduan FGD)."),
    ("P4", "P", "Notulensi dan transkrip FGD", "Catatan lengkap kedua sesi FGD",
     2, "sesi", 1, "kali", 0, None,
     "Pekerjaan tim. Tanpa biaya tambahan untuk sementara. Harga Rp750rb per sesi."),
    ("P5", "P", "Laporan sintesis survei dan FGD", "Bahan pembuka Sesi 11-14 pada 12 Des",
     1, "dokumen", 1, "kali", 0, None,
     "Pekerjaan tim. Tanpa biaya tambahan untuk sementara. Harga Rp5jt, setara pagu SBM penyusunan modul."),
    ("P6", "P", "Penyelarasan materi narasumber", "Briefing narasumber dengan temuan survei dan FGD",
     1, "paket", 1, "kali", 0, None,
     "Pekerjaan tim. Tanpa biaya tambahan untuk sementara. Harga Rp1jt."),
    ("P7", "P", "Platform rapat daring dan pulsa FGD", "Lisensi rapat daring dan komunikasi dengan KPwDN",
     1, "paket", 1, "kali", 300_000, 0.20,
     "Biaya nyata. Markup kecil 20%."),
    # ---- stage 2 and 3 (revision 3 lines, unchanged)
    ("A1", "A", "Penggantian pulsa fasilitator", "Komunikasi dan koordinasi selama kegiatan",
     3, "orang", 2, "hari", 125_000, 0.20,
     "Draf: Rp125rb. Markup kecil 20% (Rp150rb per orang per hari)."),
    ("A2", "A", "Honorarium fasilitator diskusi panel",
     "Psikolog, Sesi 9-10 (11 Des) dan Sesi 11-14 (12 Des)",
     3, "orang", 2, "hari", 1_000_000, 1.10,
     "Biaya ke tim tetap Rp1jt per orang per hari. Harga Rp2,1jt per orang per hari = 3 sesi x Rp700rb, yaitu pagu SBM "
     "moderator per kali. Hari 11 Des berlangsung 08.30-21.00."),
    ("A3", "A", "Desain sesi dan alat bantu diskusi",
     "Rapat persiapan, tinjauan bahan tayang, papan pesan dan matriks",
     1, "paket", 1, "kali", 2_000_000, 0.50,
     "BARU. Pekerjaan persiapan tim yang di draf tidak dibayar. Biaya ke tim Rp2jt, markup 50% (tim sendiri)."),
    ("A4", "A", "Bahan dan perlengkapan diskusi", "Cetak papan dan matriks, kartu, kertas plano, alat tulis",
     1, "paket", 1, "kali", 1_000_000, 0.20,
     "BARU. Biaya nyata alat bantu panel. Markup kecil 20%."),
    ("B1", "B", "Pengolahan dan pelaporan hasil diskusi",
     "4 dokumen output dan lampiran",
     1, "paket", 1, "kali", 4_500_000, 1.00,
     "Biaya ke tim tetap Rp4,5jt (Riskia 1,75 / Rizkita 1,75 / Vania 1). Harga Rp9jt = Rp2,25jt per dokumen, di bawah "
     "pagu SBM penyusunan modul Rp5jt per modul."),
    ("C1", "C", "Honorarium narasumber akademisi", "Sesi 6: Kajian perilaku, literasi, dan edukasi publik",
     1, "orang", 1, "kegiatan", 6_000_000, 0.50,
     "Dicky C. Pelupessy: honor Rp6jt (Galih 3 Des, naik dari Rp4jt) + transportasi lokal Rp600rb di D4 = Rp6,6jt sesuai "
     "SoW revisi. Harga ke BI dikunci Rp6jt karena proposal sudah dikirim."),
    ("C2", "C", "Honorarium tenaga ahli komunikasi visual dan branding", "Sesi 7: Strategi pesan, kanal, dan segmentasi audiens",
     1, "orang", 1, "kegiatan", 10_000_000, 0.30,
     "Danton Sihombing, bagian 1 dari Rp15jt (Galih 3 Des, naik dari Rp12,5jt; + transportasi lokal Rp600rb di D4). Harga dikunci. Sebelumnya bagian 1 dari Rp12,5jt (Galih 30 Nov). Dipisah dari C3 (Galih 1 Des) agar honor sesi tidak terlihat terlalu besar. Markup 30%."),
    ("C3", "C", "Penyusunan kerangka pesan dan contoh identitas visual", "Handout Sesi 7 untuk diskusi panel (sesuai SoW)",
     1, "paket", 1, "kali", 5_000_000, 0.30,
     "Danton Sihombing, bagian 2 dari Rp15jt. Harga dikunci. SoW: contoh kerangka pesan dan identitas visual (handout). Markup 30%."),
    ("C4", "C", "Honorarium narasumber kementerian/lembaga", "Sesi 8: Praktik baik program publik berskala nasional",
     1, "orang", 1, "kegiatan", 5_000_000, 0.40,
     "Ulfah Mahmudah (Kemendikdasmen): honor Rp5jt (Galih 3 Des, naik dari Rp3jt) + transportasi lokal Rp600rb di D4. Harga dikunci. Awalnya Markup 40% karena ASN (pagu batas tertinggi SBM)."),
    ("C5", "C", "Honorarium narasumber pendamping Sesi 7", "Strategi merek dari sisi bisnis dan konsumen, melengkapi narasumber utama",
     1, "orang", 1, "kegiatan", 5_000_000, 0.30,
     "BARU (Galih 4-5 Des). Ribka Lemuel, Strategy Associate, narasumber pendamping Sesi 7: melengkapi keahlian Danton "
     "(komunikasi visual dan identitas) dengan strategi merek dari sisi bisnis dan konsumen. Lead topik tetap Danton. "
     "Honor Rp5jt (Galih 5 Des malam, naik dari Rp3,5jt) + transportasi lokal Rp600rb di D4 (sama dengan Danton) + "
     "tiket PP maks Rp4jt di D2. Harga dikunci Rp4.550.000 (harga rev 5) agar komponen proposal tidak berubah."),
    ("D1", "D", "Uang harian tim inti Teman Journey", "10-12 Desember 2026",
     3, "orang", 3, "hari", 250_000, 0.40,
     "Tim sendiri, markup 40%. Harga Rp350rb per orang per hari."),
    ("D2", "D", "Tiket pesawat pulang-pergi Jakarta-Bali", "3 tim Teman Journey, 3 narasumber, dan 1 narasumber pendamping Sesi 7",
     7, "orang", 1, "PP", 4_000_000, 0.10,
     "Batas tiket Rp4jt per PP, termasuk Ribka (Galih 4 Des, 6 jadi 7 orang). Markup hati-hati 10% (Rp4,4jt per PP), "
     "cadangan jika tarif musim liburan naik. Pelajaran BI KPW Batam: tiket menggerus margin."),
    ("D3", "D", "Koordinator proyek", "Logistik narasumber, tiket, jadwal, dan administrasi",
     1, "orang", 1, "kegiatan", 3_000_000, 0.50,
     "BARU. Fee PM per proyek yang benar-benar dibayar: Rp3jt (ExpenditureAnalysis, temuan 3). Markup 50%."),
    ("D4", "D", "Transportasi lokal Bali", "Bandara Ngurah Rai - Movenpick Jimbaran, 7 orang pulang-pergi",
     1, "paket", 1, "kali", 3_450_000, 0.10,
     "7 orang: 3 narasumber x Rp600rb + Ribka Rp600rb + 3 tim x Rp350rb = Rp3,45jt (Galih 3, 4 dan 5 Des). Harga dikunci "
     "Rp3.685.000 (harga rev 5). Ditulis per paket "
     "karena tarif per orang berbeda. Narasumber, Ribka, dan Rizkitta menerima transportasi lokal di honornya; Riskia dan "
     "Vania dibayarkan ke taksi/rental. Markup 10%."),
]

# Internal payout per person (the draft's "SDM INTERNAL" block), for checking only.
TEAM_PAYOUT = {"Riskia": 1_750_000, "Rizkita": 1_750_000, "Vania": 1_000_000}


# Lines priced as a fixed amount: stage 1 team work (no cost to TJ yet).
# Rev 5 (4 Des 2026): the price locks on C1-C4 and D4 are lifted. They were only there because the Rp119.977.000 price
# had gone out; with the price renegotiated to Rp150jt every narasumber line is back on Galih's markups.
FIXED_PRICE = {"P1": 3_000_000, "P2": 4_500_000, "P3": 1_050_000, "P4": 750_000, "P5": 5_000_000, "P6": 1_000_000,
               # 5 Des 2026: Ribka raised to Rp5jt + Rp600rb after the rev 5 budget went into the proposal. Prices stay
               # at rev 5 so the proposal components do not move; only the cost (and the margin) changes.
               "C5": 4_550_000, "D4": 3_685_000}


def unit_price(line):
    if line[0] in FIXED_PRICE:
        return FIXED_PRICE[line[0]]
    return round(line[8] * (1 + line[9]))


def stage_price(stage):
    """Price of one stage including its share of the management fee (for reference)."""
    groups = next(st[3] for st in STAGES if st[0] == stage)
    sub = sum(total(l, "price") for l in LINES if l[1] in groups)
    s = summary()
    return sub + round(sub * s["fee"] / s["subtotal"])


def instalments():
    first = TERMIN_1
    return [("Termin 1", "Setelah laporan sintesis survei dan FGD diserahkan (9 Des 2026)", first),
            ("Termin 2", "Setelah laporan akhir diserahkan (23 Des 2026)", summary()["price"] - first)]


def total(line, which):
    qty, frq = line[4], line[6]
    return qty * frq * (line[8] if which == "cost" else unit_price(line))


def summary():
    line_cost = sum(total(l, "cost") for l in LINES)
    sub = sum(total(l, "price") for l in LINES)
    price = CONTRACT_PRICE
    fee = price - sub
    assert fee >= 0, "line prices exceed the agreed contract price"
    galih = round(price * GALIH_FEE)
    cost = line_cost + galih
    after_tax = price * (1 - PPH23)
    gross = after_tax - cost
    net = gross * (1 - KOMISI)
    return dict(cost=cost, line_cost=line_cost, galih=galih, subtotal=sub, fee=fee, fee_rate=fee / sub, price=price,
                pph23=price * PPH23,
                after_tax=after_tax, gross=gross, komisi=gross * KOMISI, net=net, margin=net / price)


def draft_summary():
    """The draft RAB after fixing its two errors, priced at cost plus the 10% management fee."""
    cost = sum(total(l, "cost") for l in LINES)
    price = cost * (1 + MGMT_FEE)
    gross = price * (1 - PPH23) - cost
    net = gross * (1 - KOMISI)
    return dict(cost=cost, price=price, net=net, margin=net / price)


def price_for_margin(m, cost):
    """Price P with net margin m, where cost = line costs (Galih's 2% grows with P):
    (P(1 - pph23 - galih) - cost)(1 - komisi) = mP."""
    return (1 - KOMISI) * cost / ((1 - PPH23 - GALIH_FEE) * (1 - KOMISI) - m)


# ---------------------------------------------------------------- budget as shown in the proposal (Galih, 1 Des 2026)
# Three components: travel only as "operasional", and every other cost booked to the day it is used.
# Session costs and the team's per diem are split evenly between 11 and 12 Des. The project coordinator (D3) and
# the 10% management fee become "tactical project management", spread over the two days in proportion to their size.
COMPONENTS = [
    ("OPS", "Biaya Operasional", "Perjalanan tim Teman Journey dan narasumber"),
    ("D11", "Jumat, 11 Desember 2026: Masukan Top-Down, Strategi Komunikasi",
     "Luaran: materi paparan dan rekomendasi narasumber, yang menjadi dasar Tim DPU menyempurnakan strategi"),
    ("D12", "Sabtu, 12 Desember 2026: Masukan Bottom-Up dari KPwDN",
     "Luaran: laporan sintesis survei 46 KPwDN dan FGD, serta laporan hasil diskusi"),
]
ALLOC = {"D2": "OPS", "D4": "OPS", "C1": "D11", "C2": "D11", "C3": "D11", "C4": "D11", "C5": "D11",
         "P1": "D12", "P2": "D12", "P3": "D12", "P4": "D12", "P5": "D12", "P6": "D12", "P7": "D12", "B1": "D12",
         "A1": "SPLIT", "A2": "SPLIT", "A3": "SPLIT", "A4": "SPLIT", "D1": "SPLIT", "D3": "PM"}
# How split lines read in the proposal, per day.
DAY_ITEMS = {
    "D11": ["Honorarium fasilitator diskusi panel: 3 psikolog x 1 hari (Sesi 9 dan 10)",
            "Desain sesi, alat bantu, dan bahan diskusi", "Uang harian tim Teman Journey: 3 orang",
            "Tactical project management: 1 koordinator proyek"],
    "D12": ["Honorarium fasilitator diskusi panel: 3 psikolog x 1 hari (Sesi 11 sampai 14)",
            "Desain sesi, alat bantu, dan bahan diskusi", "Uang harian tim Teman Journey: 3 orang",
            "Tactical project management: 1 koordinator proyek"],
}
# Head counts shown next to single-line items so each figure is easy to justify.
VOL_LABEL = {
    "D2": "7 orang (3 tim Teman Journey, 3 narasumber, dan 1 narasumber pendamping), pulang-pergi",
    "D4": "7 orang, bandara ke hotel pulang-pergi",
    "C1": "1 orang", "C2": "1 orang", "C4": "1 orang", "C5": "1 orang",
    "P3": "2 fasilitator x 2 sesi",
}
# Everyone the price pays for, for the budget note.
PERSONNEL = [("narasumber Diskusi Tenaga Ahli", 3), ("narasumber pendamping Sesi 7", 1), ("fasilitator psikolog", 3),
             ("koordinator proyek", 1)]


def item_label(line):
    return f"{line[2]}: {VOL_LABEL[line[0]]}" if line[0] in VOL_LABEL else line[2]


def proposal_allocation():
    """Rows (code, name, component, amount) that add up to the contract price, one or two per line plus the fee."""
    rows = []
    for l in LINES:
        code, amt = l[0], total(l, "price")
        a = ALLOC[code]
        if a == "SPLIT":
            rows += [(code, l[2], "D11", amt // 2), (code, l[2], "D12", amt - amt // 2)]
        elif a != "PM":
            rows.append((code, l[2], a, amt))
    pm_lines = [(l[0], l[2], total(l, "price")) for l in LINES if ALLOC[l[0]] == "PM"]
    pm_lines.append(("FEE", "Biaya manajemen dan koordinasi", summary()["fee"]))
    base = {k: sum(r[3] for r in rows if r[2] == k) for k in ("D11", "D12")}
    share11 = base["D11"] / (base["D11"] + base["D12"])
    for code, name, amt in pm_lines:
        a11 = int(round(amt * share11, -3))
        rows += [(code, name, "D11", a11), (code, name, "D12", amt - a11)]
    assert sum(r[3] for r in rows) == summary()["price"]
    return rows


def proposal_components():
    """(key, title, note, items, amount) in proposal order."""
    rows = proposal_allocation()
    out = []
    for key, title_, note in COMPONENTS:
        if key == "OPS":
            items = [item_label(l) for l in LINES if ALLOC[l[0]] == "OPS"]
        else:
            items = [item_label(l) for l in LINES if ALLOC[l[0]] == key] + DAY_ITEMS[key]
        out.append((key, title_, note, items, sum(r[3] for r in rows if r[2] == key)))
    return out


if __name__ == "__main__":
    s, ds = summary(), draft_summary()
    print("cost", s["cost"], "| draft fixed price", ds["price"], f"margin {ds['margin']:.1%}")
    print("proposal price", s["price"], f"net {s['net']:,.0f} margin {s['margin']:.1%}", "galih fee", s["galih"],
          f"| subtotal {s['subtotal']:,} fee {s['fee']:,} ({s['fee_rate']:.1%})", "| cost", s["cost"])
    nf = (s["subtotal"] * (1 - PPH23) - s["cost"]) * (1 - KOMISI)
    print("without fee", s["subtotal"], f"margin {nf / s['subtotal']:.1%}")
    for l in LINES:
        print(l[0], l[8], unit_price(l), total(l, "cost"), total(l, "price"))
    for t in instalments():
        print(t)
    for m in (0.20, 0.26, 0.30):
        print(f"price for {m:.0%}: {price_for_margin(m, s['line_cost']):,.0f}")


# ---------------------------------------------------------------- who gets paid (for the team RAB payout tracker)
# (payee, line code, amount spec, PPh rate withheld by TJ, due, note)
# amount spec: "unit"  = unit cost x frq (one person's share of a per-person line)
#              "line"  = the whole line cost
#              int     = a fixed amount (blue input in Excel)
PAYOUTS = [
    ("Platform daring dan pulsa tim", "P7", "line", 0.0, "Sebelum 3 Des", "Langganan rapat daring dan pulsa FGD"),
    ("Riskia", "A1", "unit", 0.0, "Setelah BI membayar", "Pulsa 2 hari"),
    ("Rizkita", "A1", "unit", 0.0, "Setelah BI membayar", "Pulsa 2 hari"),
    ("Vania", "A1", "unit", 0.0, "Setelah BI membayar", "Pulsa 2 hari"),
    ("Riskia", "A2", "unit", 0.0, "Setelah BI membayar", "Fasilitator 2 hari"),
    ("Rizkita", "A2", "unit", 0.0, "Setelah BI membayar", "Fasilitator 2 hari"),
    ("Vania", "A2", "unit", 0.0, "Setelah BI membayar", "Fasilitator 2 hari"),
    ("Riskia", "A3", 1_000_000, 0.0, "Setelah BI membayar", "Usulan pembagian, konfirmasi"),
    ("Rizkita", "A3", 500_000, 0.0, "Setelah BI membayar", "Usulan pembagian, konfirmasi"),
    ("Vania", "A3", 500_000, 0.0, "Setelah BI membayar", "Usulan pembagian, konfirmasi"),
    ("Vendor cetak dan ATK", "A4", "line", 0.0, "Sebelum 9 Des", "Dibayar saat belanja"),
    ("Riskia", "B1", 1_750_000, 0.0, "Setelah BI membayar", "Dari draf RAB"),
    ("Rizkita", "B1", 1_750_000, 0.0, "Setelah BI membayar", "Dari draf RAB"),
    ("Vania", "B1", 1_000_000, 0.0, "Setelah BI membayar", "Dari draf RAB"),
    ("Dicky C. Pelupessy", "C1", "line", 0.025, "25-30 Des 2026 (SoW)", "PPh 21 bukan pegawai, perkiraan 2,5%"),
    ("Dicky C. Pelupessy", "D4", 600_000, 0.025, "25-30 Des 2026 (SoW)", "Transportasi lokal, masuk total honor Rp6,6jt (SoW revisi)"),
    ("Danton Sihombing", "C2", "line", 0.025, "25-30 Des 2026 (SoW)", "Honor sesi. PPh 21 bukan pegawai, perkiraan 2,5%. SoW perlu diubah ke total Rp15,6jt"),
    ("Danton Sihombing", "C3", "line", 0.025, "25-30 Des 2026 (SoW)", "Kerangka pesan dan contoh identitas visual. Bagian dari total Rp15jt"),
    ("Danton Sihombing", "D4", 600_000, 0.025, "25-30 Des 2026 (SoW)", "Transportasi lokal, masuk total honor Rp15,6jt"),
    ("Ulfah Mahmudah", "C4", "line", 0.15, "25-30 Des 2026 (SoW)", "PPh 21 ASN final: Gol. III 5%, Gol. IV 15%. Cek golongan"),
    ("Ulfah Mahmudah", "D4", 600_000, 0.15, "25-30 Des 2026 (SoW)", "Transportasi lokal, masuk total honor Rp5,6jt"),
    ("Ribka Lemuel", "C5", "line", 0.025, "25-30 Des 2026 (SoW)",
     "Pendamping Sesi 7. PPh 21 bukan pegawai, perkiraan 2,5%. Total SoW Rp5,6jt (Galih 5 Des)"),
    ("Ribka Lemuel", "D4", 600_000, 0.025, "25-30 Des 2026 (SoW)", "Transportasi lokal, masuk total honor Rp5,6jt"),
    ("Riskia", "D1", "unit", 0.0, "Sebelum 10 Des", "Uang harian 3 hari"),
    ("Rizkita", "D1", "unit", 0.0, "Sebelum 10 Des", "Uang harian 3 hari"),
    ("Vania", "D1", "unit", 0.0, "Sebelum 10 Des", "Uang harian 3 hari"),
    ("Maskapai / agen perjalanan", "D2", "line", 0.0, "Segera, sebelum 4 Des", "7 tiket PP (termasuk Ribka), maks Rp4jt per PP. Talangan terbesar"),
    ("Koordinator proyek (nama dikonfirmasi)", "D3", "line", 0.0, "Setelah BI membayar", "Tarif PM per proyek"),
    ("Rizkita", "D4", 350_000, 0.0, "Sebelum 10 Des",
     "Transportasi lokal Bali masuk ke honor, seperti SoW Dicky (Galih 3 Des). Tarif tim Rp350rb PP"),
    ("Taksi / rental mobil Bali", "D4", 700_000, 0.0, "9-13 Des", "Riskia dan Vania, 2 x Rp350rb. Simpan bukti bayar"),
    ("Galih", "FEE", "line", 0.0, "Setelah Termin 2 masuk", "Management fee 2% dari nilai kontrak (internal, tidak tampil ke BI)"),
]
