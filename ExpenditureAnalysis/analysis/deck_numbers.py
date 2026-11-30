"""
Step 5: every number the spending deck shows, computed from output/lines_classified.csv (the clean ledger).

Run from financial-estimations/:   python3 ExpenditureAnalysis/analysis/deck_numbers.py
Writes:
    output/deck_numbers.json   all figures the deck uses (build_spending_deck.py reads it)
    output/periods.csv         spend by year, half and quarter, split into five buckets
    output/months.csv          spend by month, split into the same five buckets
Hand-typed inputs (raw tab totals, known revenue, benchmarks, cost estimates) live in reference.py.

Buckets used for the time views (each line lands in exactly one):
    delivery  = D1-D7 (direct program cost)
    selling   = M1-M3 marketing + D8 sales commission
    fixed     = everything else whose cost behaviour is Fixed (people, office, software)
    other     = the rest: one-off fit-out, team events, training, strategy, travel, unclear
Wider "growth" share (year and half view) = M + S + T + D8: marketing, sales, software, training, strategy.
"""
import csv
import json
import sys
from collections import defaultdict
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import reference as R  # noqa: E402

ROOT = HERE.parent
LINES = ROOT / "output" / "lines_classified.csv"
OUT_J = ROOT / "output" / "deck_numbers.json"
OUT_P = ROOT / "output" / "periods.csv"
OUT_M = ROOT / "output" / "months.csv"

MONTHS = ["2025-07", "2025-08", "2025-09", "2025-10", "2025-11", "2025-12", "2026-01", "2026-02", "2026-03",
          "2026-04", "2026-05", "2026-06", "2026-07", "2026-08", "2026-09", "2026-10", "2026-11"]
MISSING = {"2026-07"}                                  # no tab in the raw file
MNAME = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
LINE_NAMES = {"D1": "Lead facilitators and speakers", "P1": "Founder salary (director)", "P2": "Staff pay",
              "D6": "Program travel", "D2": "Event crew and PMs", "D3": "Judges and assessors",
              "A1": "One-off fit-out and furniture", "D4": "Psychologist sessions", "D5": "Coreitera assessments",
              "P3": "Interns", "T2": "Training and certification", "D7": "Materials", "S1": "Software and subscriptions",
              "G1": "Non-program travel", "D8": "Sales commission", "U1": "Unclear (to confirm)", "O1": "Office rent and running",
              "O2": "Office supplies", "O3": "Bank and admin", "M1": "Paid ads", "M2": "Brand events, PR, tickets",
              "M3": "Merchandise and brand materials", "T1": "Team planning (Raker)", "T3": "Strategy and program development"}


def load():
    rows = list(csv.DictReader(open(LINES)))
    for r in rows:
        r["m"] = float(r["amount_rp"]) / 1e6
    return rows


def bucket(r):
    c = r["category_code"]
    if c[0] == "M" or c == "D8":
        return "selling"
    if c[0] == "D":
        return "delivery"
    if r["cost_behaviour"] == "Fixed":
        return "fixed"
    return "other"


def growth(r):
    c = r["category_code"]
    return c[0] in "MST" or c == "D8"


def mix_group(r):
    c = r["category_code"]
    if growth(r):
        return "growth"
    if c[0] == "D":
        return "delivery"
    if c[0] == "P":
        return "people"
    return "other"


def rnd(x, d=2):
    return round(x, d)


def period_keys(m):
    y, mm = m.split("-")
    mm = int(mm)
    return {"year": y, "half": f"H{1 if mm <= 6 else 2} {y}", "quarter": f"Q{(mm - 1) // 3 + 1} {y}"}


def main():
    rows = load()
    y26 = [r for r in rows if r["year"] == "2026"]
    y25 = [r for r in rows if r["year"] == "2025"]
    tot26 = sum(r["m"] for r in y26)
    months26 = len({r["month"] for r in y26})
    N = {"source": str(LINES.relative_to(ROOT)), "lines": len(rows), "missing_months": sorted(MISSING)}

    # ---------------- totals
    N["total_2025"] = rnd(sum(r["m"] for r in y25))
    N["total_2026"] = rnd(tot26)
    N["months_2026"] = months26
    N["avg_month_2026"] = rnd(tot26 / months26)
    N["total_all"] = rnd(N["total_2025"] + N["total_2026"])
    N["months_all"] = len({r["month"] for r in rows})

    # ---------------- by line (2026)
    code = defaultdict(float)
    for r in y26:
        code[r["category_code"]] += r["m"]
    lines = sorted(code.items(), key=lambda kv: -kv[1])
    N["lines_2026"] = [{"code": c, "name": LINE_NAMES.get(c, c), "rp_m": rnd(v), "share": rnd(v / tot26, 4)} for c, v in lines]
    N["top8_share_2026"] = rnd(sum(v for _, v in lines[:8]) / tot26, 4)
    grp = defaultdict(float)
    for r in y26:
        grp[r["nature_group"]] += r["m"]
    N["groups_2026"] = {k: rnd(v) for k, v in sorted(grp.items())}
    beh = defaultdict(float)
    for r in y26:
        beh[r["cost_behaviour"]] += r["m"]
    N["behaviour_2026"] = {k: rnd(v) for k, v in beh.items()}
    N["delivery_2026"] = rnd(sum(v for k, v in grp.items() if k.startswith("1.")))
    N["people_2026"] = rnd(sum(v for k, v in grp.items() if k.startswith("2.")))
    mk = defaultdict(float)
    for r in rows:
        if r["category_code"][0] == "M":
            mk[(r["year"], r["category_code"])] += r["m"]
    N["marketing_2026"] = rnd(sum(v for (y, _), v in mk.items() if y == "2026"))
    N["marketing_2026_split"] = {c: rnd(v) for (y, c), v in mk.items() if y == "2026"}
    N["marketing_all"] = rnd(sum(mk.values()))
    N["software_2026"] = rnd(code["S1"])
    N["training_2026"] = rnd(code["T2"])
    N["office_2026"] = rnd(code["O1"] + code["O2"] + code["O3"])

    # ---------------- months
    mon = {m: defaultdict(float) for m in MONTHS}
    for r in rows:
        mon[r["month"]][bucket(r)] += r["m"]
    mrows = []
    for m in MONTHS:
        d = mon[m]
        t = sum(d.values())
        lab = MNAME[int(m[5:]) - 1] + " " + m[2:4]
        mrows.append({"month": m, "label": lab, "missing": m in MISSING, "total": rnd(t), **{k: rnd(d[k]) for k in
                      ("fixed", "delivery", "selling", "other")}})
    N["months"] = mrows
    live = [x for x in mrows if not x["missing"]]
    idle = [x for x in live if x["delivery"] < R.NEAR_IDLE_DELIVERY_M]
    N["near_idle_months"] = [x["label"] for x in idle]
    N["near_idle_fixed"] = rnd(sum(x["fixed"] for x in idle))
    N["selling_all"] = rnd(sum(x["selling"] for x in live))
    N["selling_per_month"] = rnd(N["selling_all"] / len(live))
    N["selling_share_all"] = rnd(N["selling_all"] / sum(x["total"] for x in live), 4)
    N["peak_month"] = max(live, key=lambda x: x["total"])
    q1 = [x for x in live if x["month"] in ("2026-01", "2026-02", "2026-03", "2026-04")]
    N["jan_apr_2026"] = {"delivery": rnd(sum(x["delivery"] for x in q1)), "fixed": rnd(sum(x["fixed"] for x in q1))}

    # ---------------- periods (year, half, quarter)
    per = defaultdict(lambda: defaultdict(float))
    pmon = defaultdict(set)
    for r in rows:
        for kind, key in period_keys(r["month"]).items():
            per[(kind, key)][bucket(r)] += r["m"]
            per[(kind, key)]["mix_" + mix_group(r)] += r["m"]
            per[(kind, key)]["total"] += r["m"]
            pmon[(kind, key)].add(r["month"])
    order = {"year": 0, "half": 1, "quarter": 2}

    def sort_key(k):
        kind, key = k
        y = key[-4:]
        return (order[kind], y, key)
    prow = []
    for k in sorted(per, key=sort_key):
        d, ms = per[k], sorted(pmon[k])
        n = len(ms)
        prow.append({"kind": k[0], "period": k[1], "months": n, "first": ms[0], "last": ms[-1], "total": rnd(d["total"]),
                     "per_month": rnd(d["total"] / n),
                     **{f"{b}_per_month": rnd(d[b] / n) for b in ("fixed", "delivery", "selling", "other")},
                     **{f"share_{g}": rnd(d["mix_" + g] / d["total"], 4) for g in ("delivery", "people", "growth", "other")}})
    N["periods"] = prow
    with open(OUT_P, "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(prow[0].keys()))
        w.writeheader(); w.writerows(prow)
    with open(OUT_M, "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(mrows[0].keys()))
        w.writeheader(); w.writerows(mrows)
    g25 = defaultdict(float)
    for r in y25:
        if growth(r):
            g25[r["category_code"]] += r["m"]
    N["growth_2025_split"] = {c: rnd(v) for c, v in g25.items()}

    # ---------------- programs (2026 direct cost)
    prog = defaultdict(float)
    for r in y26:
        if r["category_code"][0] == "D" and r["client_type"] not in ("Overhead", "Internal"):
            prog[r["program"]] += r["m"]
    N["programs_2026"] = [{"program": p, "direct_m": rnd(v)} for p, v in sorted(prog.items(), key=lambda kv: -kv[1])[:10]]
    boot = [p for p in prog if "bootcamp" in p.lower()]
    batam = [p for p in prog if "batam" in p.lower()]
    rev = list(R.KNOWN_REV.values())[0][0]
    bc = sum(prog[p] for p in boot)
    N["bootcamp"] = {"programs": boot, "direct_m": rnd(bc), "revenue_m": rev, "multiple": rnd(rev / bc, 2), "rule": R.PRICE_RULE_MULTIPLE}
    N["batam"] = {"programs": batam, "direct_m": rnd(sum(prog[p] for p in batam)),
                  "travel_m": rnd(sum(r["m"] for r in y26 if r["program"] in batam and r["category_code"] == "D6")),
                  "kpw_price": list(R.KPW_PRICE_RANGE_M)}
    ct = defaultdict(float)
    for r in y26:
        if r["category_code"][0] == "D" and r["client_type"] not in ("Overhead", "Internal"):
            ct[r["client_type"]] += r["m"]
    N["client_type_2026"] = {k: rnd(v) for k, v in sorted(ct.items(), key=lambda kv: -kv[1])}

    # ---------------- people
    def founder(r):
        return ("Galih" if "galih" in r["item"].lower() else "Riskia") if r["payee_type"] == "Founder" else ""
    fp = defaultdict(float)
    for r in y26:
        f = founder(r)
        if not f:
            continue
        c = r["category_code"]
        part = "salary" if c == "P1" else "fees" if c in ("D1", "D2", "D3", "D4") else "travel" if c == "D6" else None
        if part:
            fp[(f, part)] += r["m"]
    N["founder_2026"] = {"salary": rnd(fp[("Riskia", "salary")] + fp[("Galih", "salary")]),
                         "fees": rnd(fp[("Riskia", "fees")] + fp[("Galih", "fees")]),
                         "fees_second_founder": rnd(fp[("Galih", "fees")]),
                         "travel": rnd(fp[("Riskia", "travel")] + fp[("Galih", "travel")])}
    ft = sum(N["founder_2026"][k] for k in ("salary", "fees", "travel"))
    N["founder_2026"].update(total=rnd(ft), per_month=rnd(ft / months26), share=rnd(ft / tot26, 4))
    N["founder_fees_2025"] = rnd(sum(r["m"] for r in y25 if founder(r) == "Riskia" and r["category_code"] in ("D1", "D2", "D3", "D4")))
    N["staff_fees_2026"] = rnd(sum(r["m"] for r in y26 if r["payee_type"] == "Staff" and r["category_code"] in ("D1", "D2", "D3", "D4")))
    N["staff_pay_2026"] = rnd(code["P2"])
    N["interns_2026"] = rnd(code["P3"])
    fr = defaultdict(float)
    for r in y26:
        if r["fronted_by"]:
            fr[r["fronted_by"]] += r["m"]
    N["fronted_2026"] = {k: rnd(v) for k, v in sorted(fr.items(), key=lambda kv: -kv[1])}
    N["fronted_2026_total"] = rnd(sum(fr.values()))
    N["not_yet_paid_2026"] = rnd(sum(r["m"] for r in y26 if "Not yet paid" in r["flags"]))
    N["flagged_lines"] = sum(1 for r in rows if r["flags"])

    # ---------------- one-offs and team events
    N["fitout_2026"] = rnd(code["A1"])
    N["paving_2026"] = rnd(sum(r["m"] for r in y26 if "paving" in r["item"].lower() or "paving" in r["raw_note"].lower()))
    N["raker_2025"] = rnd(sum(r["m"] for r in y25 if r["category_code"] == "T1"))
    N["strategy_2025"] = rnd(sum(r["m"] for r in y25 if r["category_code"] == "T3"))
    N["travel_2026"] = rnd(code["D6"])
    N["lead_fees_2026"] = rnd(code["D1"])
    N["psych_2026"] = rnd(code["D4"])

    # ---------------- reconciliation (raw tab totals vs clean)
    clean = {x["month"]: x["total"] for x in mrows}
    rec = []
    for m, tab, cell, raw, why in R.REC:
        if m in MISSING:
            continue
        rec.append({"month": m, "raw": rnd(raw / 1e6), "clean": clean[m], "diff": rnd(clean[m] - raw / 1e6),
                    "short": R.REC_SHORT.get(m, "")})
    N["reconciliation"] = rec
    N["overstatement_sep_nov_2026"] = rnd(-sum(x["diff"] for x in rec if x["month"] in ("2026-09", "2026-10", "2026-11")))
    N["matching_months"] = [x["month"] for x in rec if abs(x["diff"]) < 0.005]

    # ---------------- peer comparison (share of cost; peers converted from % of revenue)
    conv = lambda v: v / (1 - R.ASSUMED_MARGIN)                                      # noqa: E731
    B = R.BENCHMARKS
    pct = lambda key: [rnd(conv(B[key][0]), 1), rnd(conv(B[key][1]), 1)]          # noqa: E731
    staff_share = (code["P2"] + code["P3"]) / tot26
    overhead_share = (N["office_2026"] + code["S1"] + N["marketing_2026"]) / tot26
    train_pp = code["T2"] / R.TEAM_HEADCOUNT
    peer_train_pp = B["training_usd"][0] * R.USD_IDR / 1e6
    N["compare"] = [
        {"line": "Direct delivery", "tj": rnd(N["delivery_2026"] / tot26 * 100, 1), "unit": "%", "peer": pct("delivery"), "flag": "ok"},
        {"line": "Founder pay", "tj": rnd(N["founder_2026"]["share"] * 100, 1), "unit": "%", "peer": pct("owner"), "flag": "over"},
        {"line": "Staff and interns", "tj": rnd(staff_share * 100, 1), "unit": "%", "peer": pct("admin"), "flag": "watch"},
        {"line": "Marketing", "tj": rnd(N["marketing_2026"] / tot26 * 100, 1), "unit": "%", "peer": pct("marketing"), "flag": "under"},
        {"line": "Software and systems", "tj": rnd(code["S1"] / tot26 * 100, 1), "unit": "%", "peer": pct("it"), "flag": "under"},
        {"line": "Training per person", "tj": rnd(train_pp, 1), "unit": "Rp M", "peer": [rnd(peer_train_pp, 1)] * 2, "flag": "under"},
        {"line": "Office and overhead", "tj": rnd(overhead_share * 100, 1), "unit": "%", "peer": pct("overhead"), "flag": "under"},
        {"line": "Finance and compliance", "tj": 0.0, "unit": "%", "peer": None, "flag": "missing"},
    ]
    mlo, mhi = pct("marketing")
    N["marketing_gap_x"] = [rnd(mlo / (N["marketing_2026"] / tot26 * 100), 1), rnd(mhi / (N["marketing_2026"] / tot26 * 100), 1)]

    # ---------------- cost to close the gaps (first estimates from reference.GAP_COST_M)
    G = R.GAP_COST_M
    mk_target = G["marketing_target_share_of_cost"] * N["avg_month_2026"]
    mk_now = N["marketing_2026"] / months26
    N["gap_cost"] = {"marketing_now_month": rnd(mk_now), "marketing_target_month": rnd(mk_target),
                     "marketing_add_month": rnd(mk_target - mk_now), "accountant_month": G["accountant_month"],
                     "systems_month": G["systems_month"], "certification_once": G["certification_per_person"] * G["certify_people"]}
    gc = N["gap_cost"]
    gc["monthly_total"] = rnd(gc["marketing_add_month"] + gc["accountant_month"] + gc["systems_month"])
    gc["monthly_with_cert"] = rnd(gc["monthly_total"] + gc["certification_once"] / 12)

    OUT_J.write_text(json.dumps(N, indent=1))
    print(f"wrote {OUT_J.name}, {OUT_P.name}, {OUT_M.name}")
    print(f"2026 total {N['total_2026']} ({months26} months, {N['avg_month_2026']}/month) · lines {N['lines']} · flagged {N['flagged_lines']}")
    print(f"near-idle months {N['near_idle_months']} fixed {N['near_idle_fixed']} · selling all {N['selling_all']} ({N['selling_per_month']}/month)")
    print(f"overstatement Sep-Nov 2026 {N['overstatement_sep_nov_2026']} · bootcamp {N['bootcamp']} · batam {N['batam']}")
    print("founder", N["founder_2026"], "fronted", N["fronted_2026_total"], "not yet paid", N["not_yet_paid_2026"])
    for p in prow:
        print(f"{p['kind']:8s} {p['period']:8s} {p['months']:2d} mo  total {p['total']:6.1f}  /mo {p['per_month']:5.1f}  "
              f"deliv {p['delivery_per_month']:5.1f} sell {p['selling_per_month']:4.1f}  growth {p['share_growth']:.0%} people {p['share_people']:.0%}")
    for c in N["compare"]:
        print(c)
    print("gap cost", gc)


if __name__ == "__main__":
    main()
