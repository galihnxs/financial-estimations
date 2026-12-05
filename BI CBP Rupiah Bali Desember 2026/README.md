# BI CBP Rupiah 2027: Evaluasi Implementasi Program (pre-event 1-9 Des, Bali 11-12 Desember 2026)

Proposal from Teman Journey to Bank Indonesia (DPU) to support the CBP Rupiah 2027 design program. Three stages:
1. **Pre-event, 1-9 Des:** a reflection and evaluation survey sent to 46 KPwDN, an online FGD on 3-4 Des with 3 KPwDN that run the program well and 3 that need to do better, and a synthesis report that feeds the 12 Des sessions. Already agreed with DPU.
2. **Event, 11-12 Des, Movenpick Jimbaran:** 11 Des is the top-down input (three narasumber plus the panel, Sesi 6-10). 12 Des is the bottom-up input from KPwDN (Sesi 11-14). 10 Des (DPU's survey day with Beerka) is not our deliverable and is left out of the proposal.
3. **Reporting, until 23 Des.**

## Rev 5: contract Rp150jt and Ribka Lemuel (4-5 Des 2026)

The price is agreed at **Rp150.000.000**, and **Ribka Lemuel** (Strategy Associate) joins Sesi 7 as **narasumber pendamping** (Galih 5 Des: not a facilitator). Her skills complement Danton's: he brings visual communication and brand identity, she brings brand strategy from the business and consumer side. **Danton stays the lead for the topic.**

| | Rev 4 (3 Des) | **Rev 5** |
|---|---|---|
| Price to BI | Rp119.977.000 | **Rp150.000.000** |
| Cost TJ pays out | Rp75.049.540 | Rp83.650.000 (incl. Ribka Rp8jt and Galih 2% = Rp3jt) |
| Net profit after PPh 23 | Rp42,5jt | **Rp63.350.000** |
| Net margin | 35,4% | **42,2%** |
| Termin 1 / Termin 2 | Rp21.516.000 / Rp98.461.000 | Rp21.516.000 / **Rp128.484.000** |

How the Rp150jt is built (`rab_data.py`):
- `CONTRACT_PRICE = 150_000_000`. Every line keeps Galih's markup and the **management fee is the balancing figure** (fee = contract price minus line prices, Rp21.555.000 = 16,8% of the subtotal). BI only sees the three component subtotals, so the fee size is not visible.
- The price locks on C1-C4 and D4 are lifted (they were only there because the Rp119.977.000 price had gone out): Dicky Rp9jt, Danton Rp13jt + Rp6,5jt, Ulfah Rp7jt.
- Ribka: **C5** honor Rp3,5jt (markup 30%, like Danton), **D2** flights now 7 people at Rp4jt max, **D4** local transport now one package of Rp3,35jt for 7 people (her Rp500rb included). Payouts: Rp4jt in her SoW (PPh 21 estimate 2,5%), paid 25-30 Des like the narasumber.
- Termin 1 stays Rp21.516.000 (stage 1 scope unchanged), Termin 2 takes the rest (`TERMIN_1`).
- Proposal components: Operasional Rp34.485.000, 11 Des Rp65.176.000, 12 Des Rp50.339.000.

Files changed: `[RAB] ... 1-23 Desember - Rev 5.xlsx` (Rev 4 kept for reference), the internal workbook, both `Final - Proposal ...` docx and PDF, and the new `SoW_Narasumber Pendamping Sesi 7 - Ribka Lemuel - ...` docx and PDF (with a table of how her skills complement Danton's). Ribka's profile card is `build/narasumber_pendamping_sesi7_ribka.png` (from `source/photos/ribka_lemuel_profil.jpg`, built by `make_card_ribka.py`).

In the proposal (both versions): Danton's row in the narasumber table says "Didampingi Ribka Lemuel (Strategy Associate), narasumber pendamping", the 11 Des agenda says "Narasumber utama dan pendamping dari kami", and a new page "Sesi 7: Narasumber Pendamping" (how the two complement each other, her topics, her card) follows the Sesi 7 page, which is unchanged. Priced version only: price card, budget (7 people for flights and transport, a bullet for her, new subtotals), personnel note (8 people), termin and Ketentuan. Like the other narasumber she is not on the Tim Pelaksana page.

Rebuild (Windows, from this folder; LibreOffice does the recalculation and the PDFs):

```bash
python build/build_rab.py --recalc
python build/build_rab_tim.py --recalc                 # writes Rev 5
python build/make_card_ribka.py
python build/build_final_rev5.py "Final - <name>.docx" "Final - <name> (harga disamarkan).docx"   # start from the rev 4 Final files (git)
soffice --headless --convert-to pdf --outdir <tmp> "Final - <name>.docx"   # then:
python build/toc_refresh.py "Final - <name>.docx" "<tmp>/Final - <name>.pdf"   # TOC page numbers from the render
python build/build_sow_ribka.py "SoW_Narasumber Pendamping Sesi 7 - Ribka Lemuel - ....docx"
```

The Final files are patched, not rebuilt from the template, because they carry hand edits (budget bullets, TOC) that `build_proposal.py` does not reproduce.

**Ribka raised, 5 Des 2026 evening:** honorarium Rp5.000.000 + local transport Rp600.000 (same as Danton) = **Rp5.600.000** in `rev2.SoW_Fasilitator Pendamping Sesi 7 - Ribka ...` (made from the rev SoW by `build/edit_sow_ribka_fee.py`). The contract stays Rp150jt and the proposal does not change: C5 and D4 prices are locked at their rev 5 amounts (`FIXED_PRICE`), so only cost moves. Cost Rp85.250.000 (+Rp1,6jt), net profit **Rp61.750.000**, net margin **41,2%**. Termin 1/2 unchanged.

**Danton rev3, 5 Des 2026:** `rev3.SoW_Narasumber Sesi 7 - Danton ...` = rev2 plus three fixes (`build/edit_sow_danton_rev3.py`): comma in the fee sentence, which now names the handout (C3); the handout added to Deliverables and as a Ruang Lingkup row (due 9 Des); a Revisi clause before Penyelesaian Pekerjaan. Fee unchanged at Rp15.600.000.

**Ribka rev3, 5 Des 2026:** `rev3.SoW_Narasumber Pendamping Sesi 7 - Ribka ...` = rev2 with her role renamed to **Narasumber Pendamping** everywhere (title, text, rundown, fee table, signature), matching the proposal and RAB; "Pendekatan Fasilitasi" is now "Pendekatan Penyampaian". Fee unchanged at Rp5.600.000. Built by `build/edit_sow_ribka_role.py`. Both rev3 SoWs (Danton, Ribka) are dated **Sabtu, 12 Desember 2026** (Galih 5 Des).

**SoW rev4, 5 Des 2026: Danton + Ribka move to Sesi 8 (13.45-15.45), Ulfah to Sesi 7 (10.30-11.45).** `rev4.SoW_Narasumber Pendamping Sesi 8 - Ribka ...` follows the version Galih pasted (title "Narasumber Pendamping Pakar Komunikasi dan Branding", catch-all duty line, "Pendekatan Fasilitasi", no fee table, wider referral clause) plus the three spots it still had as Sesi 7 and the 11 Des end time 15.45. `rev4.SoW_Narasumber Sesi 8 - Danton ...` gets the same swap, a 2-hour slot, a rundown that ends at Sesi 8 (old coffee break and Sesi 9-10 rows removed) and the new referral clause. Prices (Rp5,6jt, Rp15,6jt) and the date (Sabtu, 12 Desember 2026) unchanged. Built by `build/edit_sow_rev4_sesi8.py ribka|danton in out`. **Swap applied everywhere (5 Des):** both Final proposals patched in place by `build/swap_sesi_7_8_proposal.py` (Sesi 7/8 numbers swapped, narasumber table and 11 Des agenda reordered, 11 Des ends 15.45, Jeda line without the 15.15 coffee break and evening ISHOMA, Ulfah's page moved before Danton's and Ribka's, cards: `narasumber_ulfah_sesi7.png`, `narasumber_danton_sesi8.png` (session digit swapped between the two original cards), `narasumber_pendamping_sesi8_ribka.png` from `make_card_ribka.py`); TOC checked with `toc_refresh.py`. Ulfah: `rev2.SoW_Narasumber Sesi 7 - Ulfah ...` by `build/edit_sow_ulfah_sesi7.py` (no section 6: she is ASN; date still Kamis, 3 Desember 2026). Dicky's signed SoW (Google Docs, `source/`) still shows the old rundown.

## Final version (3 Des 2026)

The reviewed proposal that went to BI is `source/Final_Proposal sebagaimana dikirim ke BI.pdf` (edited in Google Docs, sent **without prices**). Our Word files now follow it exactly. From now on every proposal has two versions:

| File | What it is |
|---|---|
| `Final - Proposal ... 2026 (harga disamarkan).docx` | Same text as sent to BI: price card blank, ends at "Hasil yang Diterima Bank Indonesia" (no team, confidentiality, budget or appendices). The sent PDF is the record of this version |
| `Final - Proposal ... 2026.docx` | Same text plus the price card (Rp119.977.000), Tim Pelaksana, Kerahasiaan Data, Proposal Anggaran, termin, Ketentuan, and the legal appendices |
| `SoW_Fasilitator - Rizkitta Amanda - ....docx` | SoW for Rizkita, laid out like the narasumber SoWs. Fee Rp5.600.000 net (local transport Rp350rb included, like Dicky; TJ pays only her flight), read from `rab_data.PAYOUTS` |

What the final changed against rev 4: Sesi 9-10 (evening panel) removed from the 11 Des agenda, 11 Des now 08.30-15.00; one page each for Sesi 6, 7 and 8 with the narasumber cards; Output 5 removed and Output 4 is "Fasilitasi Sesi bersama KPwDN"; 18 and 23 Des rows removed from Jadwal Kerja; Hasil yang Diterima keeps only the synthesis report, Output 3 and the appendix; Danton is "Tenaga ahli brand strategist". Price unchanged.

Rebuild: `python build/build_final.py "<rev4>.docx" "Final - <name>.docx" "Final - <name> (harga disamarkan).docx"` and `python build/build_sow_rizkita.py "SoW_Fasilitator - ....docx"`. TOC page numbers refresh when Word opens the file.

**Narasumber fees raised (3 Des 2026, after the price went to BI):** Dicky Rp6jt, Danton Rp15jt (C2 Rp10jt + C3 Rp5jt), Ulfah Rp5jt, each plus Rp600rb local transport paid inside their fee (D4). Rizkitta also gets her Rp350rb transport in her fee; only Riskia and Vania's transport (Rp700rb) goes to a taxi/rental. Prices to BI are locked (`FIXED_PRICE` for C1-C4 and D4), so the contract stays Rp119.977.000. Cost rises Rp7.250.000 to Rp75.049.540, net profit falls to Rp42,5jt, net margin 35,4% (was 41,5%). Revised SoWs: `rev.SoW_Narasumber Sesi 7 - Danton ...` (Rp15.600.000, adds the handout and the final proposal's Sesi 7 brand audit topics) and `rev.SoW_Narasumber Sesi 8 - Ulfah ...` (Rp5.600.000), built by `build/build_sow_narasumber.py danton|ulfah <out.docx>` with fees read from `rab_data.PAYOUTS`. Dicky's revised SoW (Rp6.600.000) came from Google Docs and is in `source/`.

**SoW revisions, 5 Des 2026:** `rev2.SoW_Narasumber Sesi 7 - Danton ...` and `rev.SoW_Fasilitator Pendamping Sesi 7 - Ribka ...` (docx + pdf). Both add section 6 "Representasi dan Kolaborasi Lanjutan" (mutual referral, referral fee 2.5-10% for 12 months in a separate agreement) and leave the signing date as [ISI TANGGAL]. Danton: Sesi 6 -> Sesi 7 in Ruang Lingkup, "diskusi dan tanya jawab", Kerahasiaan Data clause. Ribka: fee set to Rp4.000.000 (empat juta rupiah) in the text and table, matching Rp3.500.000 honorarium + Rp500.000 transport. Base files are the Google Docs versions (Danton's rebuilt from the 2 Des docx plus the rev PDF text; Ribka's docx from Drive), not `build_sow_narasumber.py`. Edits: `build/edit_sow_rev_5des.py danton|ribka in.docx out.docx`.

## Files

| File | What it is |
|---|---|
| `Proposal Teman Journey - Evaluasi Implementasi Program CBP Rupiah - Bank Indonesia 2026.docx` / `.pdf` | Client proposal, 24 pages. BSN cover, then the SoW letterhead on every page (navy wave header, watermark, contact footer, from `build/letterhead_sow.png`). The program section follows the ToR: Latar Belakang, Tujuan dan Sasaran, Output, Waktu dan Tempat, Peserta dan Narasumber, Metode, Rincian Agenda (11 and 12 Des only), then TJ's scope, schedule, deliverables, team, budget |
| `[RAB] Teman Journey x Bank Indonesia 1-23 Desember - Rev 4.xlsx` | **Team RAB (use this one).** Grouped by stage. Stage 1 team lines show `tetap` (fixed price, no cost yet). Same layout as the draft. BIAYA block (red, what TJ pays) and HARGA KE BI block (green, after margin) side by side. Sheets: RAB, Pembayaran Keluar (every transfer: payee, gross, PPh withheld, net, due date, status), Uang Masuk & Sisa (invoice to net profit, two payment instalments, cash fronted), Rekap Penerima |
| `[RAB] ... 10-12 Desember - Rev 3.xlsx` | Previous version at Rp98.461.000, kept for reference |
| `[INTERNAL] RAB dan Margin - BI CBP Rupiah 2027 Bali.xlsx` | Internal only. Sheets: Asumsi, RAB (cost vs price), Margin, Koreksi Draf, SDM Internal, RAB untuk BI (line detail, send only if BI asks), Pemetaan Proposal (RAB lines to the 3 proposal components, with check) |
| `source/` | Inputs: ToR, the draft RAB (10-12 Des), and the three narasumber SoWs (Sesi 6, 7, 8) |
| `build/` | Scripts. `rab_data.py` holds every line and assumption, and both the workbook and the proposal read from it |

## Numbers (revision 4, updated 1 Des 2026)

**Rev 4, 1 Des 2026:** stage 1 added at Rp21.516.000 including the fee. For now the team's stage 1 work adds no cost, because it's covered by the team pay agreed in rev 3 (Galih). The only new cost is P7, the online platform and pulsa (Rp300rb). Stages 2 and 3 are exactly rev 3.

**Galih's management fee (1 Des 2026):** 2% of the contract value, Rp2.399.540, is booked as a cost and paid to Galih after Termin 2. It's internal only: it sits on the cost side of the fee row in the team RAB and in Pembayaran Keluar, and never appears in the proposal. Set in `rab_data.py` as `GALIH_FEE`.

| | Draft (cost + 10% fee) | Rev 3 | **Rev 4** |
|---|---|---|---|
| Price to BI | Rp71.610.000 | Rp98.461.000 | **Rp119.977.000** |
| Cost TJ pays out | Rp65.100.000 | Rp65.100.000 | Rp67.799.540 (incl. Galih 2%) |
| Net profit after PPh 23 2% (no commission) | Rp5,1jt | Rp31,4jt | **Rp49,8jt** |
| Net margin | 7,1% | 31,9% | **41,5%** |

Payment: **Termin 1 Rp21.516.000** after the synthesis report (9 Des). **Termin 2 Rp98.461.000** after the final report (23 Des). Termin 1 covers most of the Rp29,65jt TJ pays upfront.

Stage 1 prices (team lines use a fixed price, since cost is Rp0 for now):

| Code | Line | Price |
|---|---|---|
| P1 | Survey instrument design plus support filling it in, 46 KPwDN | Rp3.000.000 |
| P2 | Survey data processing and analysis | Rp4.500.000 |
| P3 | Online FGD facilitation, 2 facilitators × 2 sessions × Rp1,05jt | Rp4.200.000 |
| P4 | FGD notes and transcripts, 2 sessions | Rp1.500.000 |
| P5 | Synthesis report | Rp5.000.000 |
| P6 | Aligning narasumber material with the findings | Rp1.000.000 |
| P7 | Online platform and pulsa (cost Rp300rb, +20%) | Rp360.000 |

If the team gets paid extra for stage 1, put it in the cost column of the P lines in `rab_data.py` and remove that code from `FIXED_PRICE`.

What changed in rev 3:
- **Four real costs added** that the draft left out (Rp8,1jt): A3 session design and prep (team time, which used to be unpaid), A4 discussion materials, D3 project coordinator at Rp3jt (the PM fee TJ actually pays, see ExpenditureAnalysis), D4 local transport in Bali (the SoWs say the organiser covers it).
- **Facilitation and the report are priced against benchmarks, not cost-plus.** A2 is Rp2,1jt per facilitator per day, which is 3 sessions × the Rp700rb SBM moderator ceiling. 11 Des runs 08.30 to 21.00. B1 is Rp9jt for 4 documents (Rp2,25jt each, below the Rp5jt SBM module ceiling). Team pay is unchanged.
- **Kept as Galih set them:** C2 Danton +30% (Rp16,25jt, the line BI is most likely to question, so don't raise it), C1 +50%, C3 ASN +40%, per diem +40%, flights +10%, pulsa +20%, fee 10%.
- Rev 3 stayed under Rp100jt on purpose. **Rev 4 goes over it.** Rp100jt is the direct-procurement limit for consultancy services in Perpres 12/2021. BI's own rules may differ, so ask DPU which procurement method applies. Keep it as one contract with two instalments, not two contracts.

Why rev 2 was too thin (computed with the 10% commission at the time): TJ's fixed costs are about Rp17jt a month (about Rp21jt once rent, an accountant and BPJS are counted). This project ties up the core team for about 3 weeks of December, so it carries about Rp15jt of fixed cost. Rev 2 left about Rp4jt after that. Rev 3 leaves about Rp13jt. TJ also pays the flights and fees before BI pays.

## Rebuild

```bash
cd "BI CBP Rupiah Bali Desember 2026/build"
PY=/opt/homebrew/Caskroom/miniforge/base/envs/ind5003/bin/python3
$PY make_cover.py cover_source_cbp.png cover_cbp_2027.png
$PY make_photos.py   # photo strips from source/photos (BI photos are cropped from a 596px Canva preview because Canva blocks export)
$PY build_rab.py --recalc
$PY build_rab_tim.py --recalc   # writes Rev 4
$PY build_proposal.py template_cbp_rupiah.docx "../Proposal Teman Journey - Evaluasi Implementasi Program CBP Rupiah - Bank Indonesia 2026.docx"
./word_export.sh "../Proposal Teman Journey - Evaluasi Implementasi Program CBP Rupiah - Bank Indonesia 2026.docx"
```

## Open points to confirm before sending

1. Dates: the ToR and the SoWs say 10-12 Des. TJ's sessions are on 11-12 Des.
2. Hotel and meals for the TJ team and narasumber are assumed to be provided by BI. If not, add them to `rab_data.py`.
3. Full names of Rizkita and Vania on the team page.
7. Budget in the proposal shows 3 components, each with one subtotal: Biaya Operasional (travel only, Rp28.710.000), 11 Des top-down (Rp44.364.000), 12 Des bottom-up (Rp46.903.000). Session costs and per diem are split evenly over the two days. The coordinator and the 10% fee appear as "Tactical project management", spread over both days. The line-by-line mapping is the Pemetaan Proposal sheet in the internal workbook (`rab_data.proposal_allocation`).
4. Report deadlines (synthesis 9 Des, draft 18 Des, final 23 Des) were proposed by us.
5. Procurement method above Rp100jt, and whether DPU accepts two instalments.
6. Team pay for stage 1 (currently Rp0 extra).
