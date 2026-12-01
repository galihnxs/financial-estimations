# BI CBP Rupiah 2027: Desain Program (Bali, 10-12 Desember 2026)

Proposal from Teman Journey to Bank Indonesia (DPU) to support the CBP Rupiah 2027 design program at Movenpick Jimbaran. TJ covers day 2 (11 Des: three narasumber plus the panel, Sesi 6-10) and day 3 (12 Des: KPwDN alignment, Sesi 11-14), then delivers the report.

## Files

| File | What it is |
|---|---|
| `Proposal Teman Journey - Desain Program CBP Rupiah 2027 - Bank Indonesia.docx` / `.pdf` | Client proposal, 26 pages. BSN cover and photos. The program section follows the ToR: Latar Belakang, Tujuan dan Sasaran, Output, Waktu dan Tempat, Peserta dan Narasumber, Metode, Rincian Agenda (all 3 days), then TJ's scope, schedule, deliverables, team, budget |
| `[RAB] Teman Journey x Bank Indonesia 10-12 Desember - Rev 3.xlsx` | **Team RAB (use this one).** Same layout as the draft. BIAYA block (red, what TJ pays) and HARGA KE BI block (green, after margin) side by side. Sheets: RAB 10-12 Des, Pembayaran Keluar (every transfer: payee, gross, PPh withheld, net, due date, status), Uang Masuk & Sisa (invoice to net profit), Rekap Penerima |
| `[INTERNAL] RAB dan Margin - BI CBP Rupiah 2027 Bali.xlsx` | Internal only. Sheets: Asumsi, RAB (cost vs price), Margin, Koreksi Draf, SDM Internal, RAB untuk BI |
| `source/` | Inputs: ToR, the draft RAB (10-12 Des), and the three narasumber SoWs (Sesi 6, 7, 8) |
| `build/` | Scripts. `rab_data.py` holds every line and assumption, and both the workbook and the proposal read from it |

## Numbers (revision 3, updated 1 Des 2026)

**1 Des 2026:** no commission (TJ handles this project directly). Danton stays at Rp12,5jt and Dicky at Rp4jt. Danton's line is split into C2 honorarium (Rp7,5jt cost, Rp9,75jt price) and C3 message framework and visual identity handout (Rp5jt cost, Rp6,5jt price). The proposal now follows the ToR section order.

| | Draft (cost + 10% fee) | Rev 2 (cost-plus markups) | **Rev 3 (sent)** |
|---|---|---|---|
| Price to BI | Rp71.610.000 | Rp79.915.000 | **Rp98.461.000** |
| Cost TJ pays out | Rp65.100.000 | Rp57.000.000 (4 costs missing) | Rp65.100.000 |
| Net profit after PPh 23 2% (no commission) | Rp5,1jt | Rp21,3jt | **Rp31,4jt** |
| Net margin | 7,1% | 26,7% | **31,9%** |

If we end up paying Danton Rp15jt and Dicky Rp5jt at the same price, the net profit is Rp27,9jt (28,3%).

What changed in rev 3:
- **Four real costs added** that the draft left out (Rp8,1jt): A3 session design and prep (team time, which used to be unpaid), A4 discussion materials, D3 project coordinator at Rp3jt (the PM fee TJ actually pays, see ExpenditureAnalysis), D4 local transport in Bali (the SoWs say the organiser covers it).
- **Facilitation and the report are priced against benchmarks, not cost-plus.** A2 is Rp2,1jt per facilitator per day, which is 3 sessions × the Rp700rb SBM moderator ceiling. 11 Des runs 08.30 to 21.00. B1 is Rp9jt for 4 documents (Rp2,25jt each, below the Rp5jt SBM module ceiling). Team pay is unchanged.
- **Kept as Galih set them:** C2 Danton +30% (Rp16,25jt, the line BI is most likely to question, so don't raise it), C1 +50%, C3 ASN +40%, per diem +40%, flights +10%, pulsa +20%, fee 10%.
- **Under Rp100jt on purpose:** Rp100jt is the direct-procurement limit for consultancy services in Perpres 12/2021. BI's own rules may differ, so check with DPU.

Why rev 2 was too thin (computed with the 10% commission at the time): TJ's fixed costs are about Rp17jt a month (about Rp21jt once rent, an accountant and BPJS are counted). This project ties up the core team for about 3 weeks of December, so it carries about Rp15jt of fixed cost. Rev 2 left about Rp4jt after that. Rev 3 leaves about Rp13jt. TJ also pays the flights and fees before BI pays.

## Rebuild

```bash
cd "BI CBP Rupiah Bali Desember 2026/build"
PY=/opt/homebrew/Caskroom/miniforge/base/envs/ind5003/bin/python3
$PY make_cover.py cover_source_cbp.png cover_cbp_2027.png
$PY build_rab.py --recalc
$PY build_rab_tim.py --recalc
$PY build_proposal.py template_cbp_rupiah.docx "../Proposal Teman Journey - Desain Program CBP Rupiah 2027 - Bank Indonesia.docx"
./word_export.sh "../Proposal Teman Journey - Desain Program CBP Rupiah 2027 - Bank Indonesia.docx"
```

## Open points to confirm before sending

1. Dates: the ToR and the SoWs say 10-12 Des. TJ's sessions are on 11-12 Des.
2. Hotel and meals for the TJ team and narasumber are assumed to be provided by BI. If not, add them to `rab_data.py`.
3. Full names of Rizkita and Vania on the team page.
4. Report deadlines (draft 18 Des, final 23 Des) were proposed by us.
