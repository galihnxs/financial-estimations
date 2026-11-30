# Teman Journey: expenditure analysis, Jul 2025 to Nov 2026

What Teman Journey actually spent, grouped into clear categories, checked against the raw monthly tabs, and compared
with the 2027 model (`CompanyWideAnalysis/TemanJourney_Model_2027_v15.xlsx`). Money is in Rupiah million (Rp M) unless stated.

## The answer in one paragraph

From January to November 2026 we spent **Rp411M**: 10 months of data, because the raw file has no July tab.
That is **Rp41.1M a month** on average. Half of it (**Rp206M, 50%**) is direct delivery cost: fees, travel and materials for paid programs.
The fixed base (founder salary, staff, interns, office and software) is about **Rp17M a month**, close to the v15 base budget.
So the cost base is not the problem. The problems are: (1) the raw monthly totals for Sep-Nov 2026 are **overstated by Rp151M**, because
blocks were copied from earlier months and subtotals were added twice; (2) some events cost more to deliver than the price rule allows;
(3) the founder is both the director and the most-used trainer; and (4) about **Rp24M** was paid from personal accounts, and
the file does not show whether it was paid back.

## Where the money went (Jan-Nov 2026)

| Group | Rp M | Share | Per month |
|---|---:|---:|---:|
| 1. Direct delivery (fees, travel, materials, Coreitera) | 206.3 | 50% | 20.6 |
| 2. People: founder salary, staff, interns | 157.4 | 38% | 15.7 |
| 3. Sales and marketing | 6.6 | 2% | 0.7 |
| 4. Software | 2.9 | 1% | 0.3 |
| 5. Office | 11.6 | 3% | 1.2 |
| 6. One-off assets and fit-out | 12.9 | 3% | 1.3 |
| 7. Team planning, training, strategy | 7.6 | 2% | 0.8 |
| 8. Non-program travel | 2.6 | 1% | 0.3 |
| 9. Unclear (to confirm) | 3.0 | 1% | 0.3 |
| **Total** | **410.9** | | **41.1** |

Jul-Dec 2025: Rp251M (6 months). These match the raw tabs to the rupiah.

The slide deck of these findings is `TJ_Spending_Review.pptx` (16 slides, built by `analysis/build_spending_deck.py`).

## Findings (CFO view: money)

1. **The raw totals cannot be trusted after August 2026.** The September, October and November tabs repeat August's Zoom, AC,
   director and retainer lines, and the Oct/Nov totals add their own subtotals again. November reads Rp138M; the real figure is **Rp57.4M** (including Rp2.3M of hotel nights paid by company debit card).
   Any cash or profit decision based on those totals is wrong. See the `Reconciliation` sheet.
2. **The Bootcamp (Aug 2026) earned 2.0x its direct cost** (Rp91M against Rp45M). That is under the 3x pricing rule.
   **BI KPW Batam cost Rp32M to deliver**, including Rp11.7M of flights. That is above the v15 KPW price (Rp20-24M). Check the invoice. If BI did not pay
   the travel, this event lost money.
3. **The 2027 model understates two delivery costs.**
   - Psychologists receive **60-70% of the session price**; v15 uses 40% (`c_b2cc`). As a result, the model overstates B2C and EAP counseling margins.
   - Project managers are paid **Rp3M per project**; v15 uses Rp2M (`pm_fee`).
4. **About Rp24M in 2026 was paid first from personal accounts** (Riskia Rp17.7M, Rina Rp5.6M, others). Rp11.8M is marked "not yet paid".
   These are debts to people. They are not in any cash forecast.
5. **Missing costs:** no July 2026 tab; no rent after June 2026; no accountant, tax, BPJS or bank fees anywhere.
   The real monthly fixed cost is higher than the file shows.
6. **One-off spending of Rp12.9M in Aug-Sep 2026** (AC, sofa, Rp5.3M of paving for parking, furniture) was paid in the two busiest
   months, mostly from personal accounts. Fine once; it needs an approval rule.

## Findings (COO view: how we deliver)

1. **The founder is the constraint.** Riskia earned delivery fees on most BI programs: Rp22M in 2026 on top of a Rp97M salary,
   and Rp38M in Jul-Dec 2025. True founder cost is about **Rp12.4M a month**, not Rp10M. The bigger issue is capacity: every
   program that needs Riskia competes with selling. Train two lead facilitators to run KPW events alone (the certification ladder in v15).
2. **Staff also earn event fees** (Rp14M in 2026, on top of Rp51M of monthly pay). That is fair, but it should follow a written rate
   card, so the cost per event is known before pricing.
3. **Costs are lumpy.** Event months cost Rp44-77M; quiet months Rp18-22M. Fees and travel go out before BI pays. Each event needs
   a cash plan: who pays travel, when, and the invoice date.
4. **The monthly file is a payment list, not a ledger.** It mixes costs with "who to transfer", copies old blocks forward and holds
   bank account numbers. Fix: one clean template per month, one SUM at the bottom, a reimbursement list with a "paid back on" date,
   and an invoice amount next to every program.

## Actions

| # | Action | Owner | By |
|---|---|---|---|
| 1 | Rebuild July 2026 from bank statements; confirm rent Jul-Nov | Admin + Riskia | 15 Dec 2026 |
| 2 | List all "ditalang" items and pay them back or record them as debts | Admin | 15 Dec 2026 |
| 3 | Add the invoice value per program (`By_Program`, yellow cells) to get real margins | Galih | 20 Dec 2026 |
| 4 | Update v15: `c_b2cc` 0.40 to 0.65, `pm_fee` 2 to 3; decide whether `o_office` 5.8 and `o_acct` 1.5 are real | Galih | before the next model run |
| 5 | New monthly template: one ledger, no copied blocks, no account numbers, program tag on every line | Admin | Jan 2027 |

## Files

| File | What it is |
|---|---|
| `TJ_Expenditure_Analysis.xlsx` | The analysis. Open **Summary**, then **By_Month**. All summary numbers are formulas over the `Lines` sheet. |
| `output/lines_classified.csv` | Every tagged line (435 lines). Same as the `Lines` sheet. |
| `output/lines_raw.csv` | Lines as pulled from the raw file, before tagging. |
| `analysis/extract.py` | Step 1: reads the raw workbook. |
| `analysis/classify.py` | Step 2: all tagging rules (programs by row range, categories by rule, explicit overrides). |
| `analysis/build_workbook.py` | Step 3: builds the workbook. |
| `analysis/recalc_excel.py` | Step 4: recalculates in Excel and checks for formula errors. |
| `analysis/reference.py` | Hand-entered values: raw tab totals, known revenue, peer benchmarks, first-estimate gap costs. Each names its source. |
| `analysis/deck_numbers.py` | Step 5: computes every deck figure from the clean lines. Writes `output/deck_numbers.json`, `output/periods.csv` (year, half, quarter) and `output/months.csv`. |
| `analysis/build_spending_deck.py` | Step 6: builds `TJ_Spending_Review.pptx` from `deck_numbers.json`. No number is typed in the deck code. |
| `analysis/render_deck.py` | Step 7 (check): exports the deck to PDF and PNGs through PowerPoint, into `output/deck_render/`. |
| `TJ_Spending_Review.pptx` | The spending review deck: the answer, year/half/quarter views, where money goes, peer comparison, actions. |

Run from `financial-estimations/`:

```bash
python3 ExpenditureAnalysis/analysis/extract.py "$HOME/Downloads/Teman Journey.xlsx"
python3 ExpenditureAnalysis/analysis/classify.py
python3 ExpenditureAnalysis/analysis/build_workbook.py
python3 ExpenditureAnalysis/analysis/recalc_excel.py
python3 ExpenditureAnalysis/analysis/deck_numbers.py
python3 ExpenditureAnalysis/analysis/build_spending_deck.py
python3 ExpenditureAnalysis/analysis/render_deck.py
```

## How lines are categorised

Each line has one **nature code**. The code says what the money buys: D = direct delivery, P = people, M = marketing, S = software,
O = office, A = one-off assets, T = team and capability, G = general travel, U = unclear.
Each line also has a **function**: Delivery, Leadership, Sales & marketing, Operations & admin, or Product & capability.
It also has a **cost behaviour** (variable, fixed, discretionary, one-off) and the **v15 model line** it feeds.
Full definitions are in the `Taxonomy` sheet.

**Rules for the raw file:** we use only the itemised list on the left of each tab. The transfer list on the right holds the same money, grouped by person.
Bank account numbers and counseling client names are removed. Rows copied from earlier months are left out, and every exclusion is explained in `Reconciliation`.

**Judgement calls to check:** "Otter" (Jul 2025), the unnamed June 2026 program, the Bootcamp and Tuban clients, and "Roadmap Teman Journey"
(tagged as internal strategy work). The Sep 2026 block treated as a copy should also be confirmed. All 84 flagged lines are orange in `Lines`, column S.
