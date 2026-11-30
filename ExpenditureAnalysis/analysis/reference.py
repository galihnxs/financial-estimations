"""
Hand-entered reference values used by build_workbook.py, deck_numbers.py and build_spending_deck.py.
Everything here is typed in by hand (not computed from the ledger). Each value names its source.
Money is in Rupiah unless the name ends in _M (Rupiah million).
"""

# ------------------------------------------------------------------ raw tab totals (for the Reconciliation sheet and the data-check slide)
# (month, raw tab, raw total cell, raw tab total in Rp, why our clean total differs)
REC = [
    ("2025-07", "Juli", "D28", 53968515, ""), ("2025-08", "Agustus", "D38", 39906674, ""),
    ("2025-09", "September", "D69", 38956590, ""), ("2025-10", "Oktober", "D45", 52384350, ""),
    ("2025-11", "November", "D31", 28445550, ""), ("2025-12", "Desember", "D48", 37240252, ""),
    ("2026-01", "Januari", "B37", 21637200, "Office items (desks, chairs, Linktree) are listed with no amounts: not counted anywhere."),
    ("2026-02", "Februari", "B25", 21677300, ""), ("2026-03", "Maret", "B25", 21440000, ""),
    ("2026-04", "April", "B20", 18304143, ""), ("2026-05", "Mei", "B37", 44029352, ""),
    ("2026-06", "Juni", "B52", 49952125, "Raw SUM starts at row 10, so the Telering lines (rows 5-8, 3.64M) were left out. We include them."),
    ("2026-07", "(no tab)", "-", 0, "No July 2026 tab. July spending did happen: August notes say Fauziani 3.0M and Laras fees were 'paid in July'."),
    ("2026-08", "Agustus26", "D59", 68938897, "Two amounts typed as text '4.000.000' (D3 Wuri, D7 Dian) are skipped by SUM (+8.0M). A paid banner typed in the note column E52 (+0.135M). We include all three."),
    ("2026-09", "September 2026", "D64", 94889110, "Rows 55-62 repeat August's Zoom, AC, Director and retainer lines (20.68M). Left out: they are not in September's own payee transfer list (e.g. Desya is paid 2.5M there, not 1.3M)."),
    ("2026-10", "Oktober 2026", "D68", 71051900, "Raw SUM adds the subtotals D14 and D28 again (21.55M), plus blocks copied from September (office items 7.26M, Zoom/AC/Director 20.68M)."),
    ("2026-11", "November 2026", "E109", 138128854, "Raw SUM adds the subtotal E69 again (55.09M), plus blocks copied from September (7.26M + 20.68M). We add 2.32M of Tuban hotel nights paid by company debit card that the raw file shows as 0."),
]
# Short reasons for the deck table (same months as REC)
REC_SHORT = {"2026-06": "Telering rows left out of the SUM", "2026-08": "Two amounts typed as text, one banner",
             "2026-09": "August block copied forward", "2026-10": "Subtotals added twice, copied blocks",
             "2026-11": "Subtotal added again, two copied blocks"}

# ------------------------------------------------------------------ revenue we know (the file is a cost list; revenue is mostly missing)
KNOWN_REV = {"Bootcamp 11-13 Aug": (91.0, "Raw file Agustus26!E62: 91,000,000 used to compute the 2.5% commission")}
PRICE_RULE_MULTIPLE = 3.0          # founders' rule: price >= 3x direct cost (fractional-cfo company reference)
KPW_PRICE_RANGE_M = (20, 24)       # BI KPW ToT price range in model v15 (Rp M)

# ------------------------------------------------------------------ peer benchmarks (% of revenue unless stated)
ASSUMED_MARGIN = 0.15              # used to turn "% of revenue" into "% of cost": share of cost = share of revenue / (1 - margin)
USD_IDR = 16000                    # rough rate for the ATD per-employee figure
TEAM_HEADCOUNT = 8                 # founders + staff + interns paid in 2026 (approximate; confirm)
BENCHMARKS = {
    # key: (low, high, unit, peer, source)
    "delivery": (50, 60, "% revenue", "Therapy group practices: clinician pay (Talkspace cost of revenue 54% sits inside)",
                 "GreenOak Accounting data via ensorahealth.com/blog/therapy-practice-financial-benchmarks; Talkspace 2024 10-K"),
    "owner": (15, 30, "% revenue", "Therapy group practices: owner pay + profit",
              "GreenOak Accounting data via ensorahealth.com/blog/therapy-practice-financial-benchmarks"),
    "admin": (5, 10, "% revenue", "Therapy group practices: admin and support pay",
              "GreenOak Accounting data via ensorahealth.com/blog/therapy-practice-financial-benchmarks"),
    "overhead": (15, 25, "% revenue", "Therapy group practices: rent, software, marketing, insurance",
                 "GreenOak Accounting data via ensorahealth.com/blog/therapy-practice-financial-benchmarks"),
    "marketing": (5, 12, "% revenue", "Professional services firms: no-growth (5%) to high-growth (12%)",
                  "hingemarketing.com 2026 High Growth Study"),
    "it": (3.5, 7.8, "% revenue", "Professional services IT spend (low confidence)", "Avasant (unverified)"),
    "training_usd": (846, 846, "USD per employee per year", "Corporate learning spend", "ATD State of the Industry (2026 report)"),
}
PEERS = [  # for the method slide
    ("Therapy group practices (GreenOak data, via Ensora Health)", "Psychology services, paid clinicians", "Clinician pay, admin pay, overhead, owner pay as % of revenue"),
    ("MindGym plc, FY to Mar 2026", "Corporate behaviour-change training", "Staff 67%, external facilitators 10% of revenue"),
    ("Talkspace, 2024 10-K", "Online therapy at scale", "Cost of revenue 54% (therapist pay)"),
    ("Hinge Marketing, 2026 study", "Professional services firms", "Marketing 5% (no growth) to 12% (high growth)"),
    ("ATD State of the Industry", "Corporate learning spend", "US$846 per employee per year"),
]

# ------------------------------------------------------------------ first-estimate costs to close the gaps (fractional-cfo Indonesian defaults; confirm)
GAP_COST_M = {"accountant_month": 1.5, "certification_per_person": 2.5, "certify_people": 2, "systems_month": 1.0,
              "marketing_target_share_of_cost": 0.05}
NEAR_IDLE_DELIVERY_M = 5.0         # a month with delivery spend under this is "near idle"
