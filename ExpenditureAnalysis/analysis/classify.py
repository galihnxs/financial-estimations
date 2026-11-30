"""
Step 2: tag every line from lines_raw.csv with program, client type, expense category, function,
cost behaviour, payee type, who fronted the money, and data-quality flags.

Run:  python3 ExpenditureAnalysis/analysis/classify.py
Out:  ExpenditureAnalysis/output/lines_classified.csv
All rules are in this file so a reviewer can see why a line sits where it does.
"""
import csv, os, re

HERE = os.path.dirname(__file__)
IN = os.path.join(HERE, "..", "output", "lines_raw.csv")
OUT = os.path.join(HERE, "..", "output", "lines_classified.csv")

# ---------------------------------------------------------------- 1. Programs (by tab row range)
# (month, first row, last row, program, client type)
P = [
 ("2025-07", 3, 8, "BI - Workshop Edukasi CBP Rupiah", "BI"),
 ("2025-07", 10, 12, "BI - Penjurian CBP Rupiah", "BI"),
 ("2025-07", 14, 16, "Otter (confirm what this is)", "Unknown"),
 ("2025-07", 18, 18, "SMAN 92 Jakarta - speaker", "School / community"),
 ("2025-07", 20, 21, "B2C counseling", "B2C"),
 ("2025-08", 4, 8, "BI KPW Manado (Aug 2025)", "BI"),
 ("2025-08", 10, 10, "BI - Workshop Edukasi CBP Rupiah", "BI"),
 ("2025-08", 12, 30, "BI - Penjurian CBP Rupiah", "BI"),
 ("2025-08", 35, 35, "B2C counseling", "B2C"),
 ("2025-09", 6, 16, "BI Solo - Pembelajaran Mendalam", "BI"),
 ("2025-09", 18, 29, "BI KPW Manado - Modul Ajar", "BI"),
 ("2025-09", 31, 43, "BI Solo - FGD", "BI"),
 ("2025-09", 45, 51, "BI Bandung - FGD", "BI"),
 ("2025-09", 57, 58, "BI Riau", "BI"),
 ("2025-10", 4, 16, "TDW Batch 3", "B2C / public event"),
 ("2025-10", 18, 23, "BI - Roadmap CBP Rupiah", "BI"),
 ("2025-10", 25, 25, "BI - Jampurnas", "BI"),
 ("2025-10", 29, 30, "B2C counseling", "B2C"),
 ("2025-11", 4, 5, "Roadmap Teman Journey (confirm: internal or client)", "Internal"),
 ("2025-11", 9, 15, "B2C counseling", "B2C"),
 ("2025-11", 24, 26, "Raker (team planning)", "Internal"),
 ("2025-12", 4, 5, "Roadmap Teman Journey (confirm: internal or client)", "Internal"),
 ("2025-12", 9, 11, "BI Sibolga (Dec 2025)", "BI"),
 ("2025-12", 12, 16, "B2C counseling", "B2C"),
 ("2025-12", 19, 19, "BI Sibolga (Dec 2025)", "BI"),
 ("2025-12", 20, 20, "Internal - intern assessment", "Internal"),
 ("2025-12", 22, 25, "B2C counseling", "B2C"),
 ("2025-12", 34, 43, "Raker (team planning)", "Internal"),
 ("2026-01", 8, 11, "B2C counseling", "B2C"),
 ("2026-02", 8, 9, "B2C counseling", "B2C"),
 ("2026-02", 22, 23, "Event Mamaya", "B2C / public event"),
 ("2026-03", 8, 9, "B2C counseling", "B2C"),
 ("2026-03", 21, 22, "Event Career Reading", "B2C / public event"),
 ("2026-04", 4, 5, "B2C counseling", "B2C"),
 ("2026-04", 8, 8, "TDW 1", "B2C / public event"),
 ("2026-04", 15, 15, "Event Career Reading", "B2C / public event"),
 ("2026-05", 5, 21, "TDW 1", "B2C / public event"),
 ("2026-05", 29, 29, "TDW 1", "B2C / public event"),
 ("2026-05", 32, 35, "BI KPw Kaltara", "BI"),
 ("2026-06", 5, 8, "Telering (corporate counseling)", "Corporate"),
 ("2026-06", 10, 21, "June program - PM + 5 speakers + 6 co-fac (confirm name)", "Unknown"),
 ("2026-06", 36, 41, "BI Cirebon", "BI"),
 ("2026-06", 43, 45, "B2C counseling", "B2C"),
 ("2026-06", 47, 51, "Art therapy workshop (team training)", "Internal"),
 ("2026-08", 3, 6, "BI Sibolga (Jul-Aug 2026)", "BI"),
 ("2026-08", 7, 42, "Bootcamp 11-13 Aug", "Corporate (confirm client)"),
 ("2026-08", 43, 43, "BI KPW Manado (Jul 2026 transport)", "BI"),
 ("2026-08", 58, 58, "B2C counseling", "B2C"),
 ("2026-09", 3, 3, "BI Sibolga (Jul-Aug 2026)", "BI"),
 ("2026-09", 4, 11, "BI KPW Manado (Sep 2026)", "BI"),
 ("2026-09", 12, 25, "BI KPW Batam", "BI"),
 ("2026-09", 26, 27, "Metro TV appearance", "Marketing / PR"),
 ("2026-09", 28, 32, "B2C counseling", "B2C"),
 ("2026-10", 17, 26, "B2C counseling", "B2C"),
 ("2026-11", 20, 26, "Halloween event 31 Oct", "B2C / public event"),
 ("2026-11", 28, 43, "Seminar Tuban", "Corporate (confirm client)"),
 ("2026-11", 45, 48, "BI - Penjurian Jampurnas", "BI"),
 ("2026-11", 50, 57, "BI - Fit & Proper Test Rupawan", "BI"),
 ("2026-11", 59, 63, "Telering (corporate counseling)", "Corporate"),
 ("2026-11", 65, 67, "B2C counseling", "B2C"),
]

def program_of(month, row):
    for m, a, b, prog, client in P:
        if m == month and a <= row <= b: return prog, client
    return "Company overhead", "Overhead"

# ---------------------------------------------------------------- 2. Category taxonomy
# code: (nature group, sub-category, cost behaviour, v15 model line)
CAT = {
 "D1": ("1. Direct delivery", "D1 Lead facilitators & speakers", "Variable", "c_* delivery cost"),
 "D2": ("1. Direct delivery", "D2 Co-facilitators, crew & project managers", "Variable", "c_* delivery cost / pm_fee"),
 "D3": ("1. Direct delivery", "D3 Judges, assessors & report writers", "Variable", "c_* delivery cost"),
 "D4": ("1. Direct delivery", "D4 Psychologist session fees", "Variable", "c_b2cc / c_eap"),
 "D5": ("1. Direct delivery", "D5 Coreitera assessments (intercompany)", "Variable", "core_fee"),
 "D6": ("1. Direct delivery", "D6 Program travel, lodging & meals", "Variable", "travel_pp"),
 "D7": ("1. Direct delivery", "D7 Program materials & supplies", "Variable", "c_* delivery cost"),
 "D8": ("1. Direct delivery", "D8 Sales commission", "Variable", "(not in model)"),
 "P1": ("2. People (fixed)", "P1 Founder / director pay", "Fixed", "f_sal1 / f_sal2"),
 "P2": ("2. People (fixed)", "P2 Staff pay, bonus & allowances", "Fixed", "L0 base team"),
 "P3": ("2. People (fixed)", "P3 Interns", "Fixed", "o_intern_mkt / o_intern_ops"),
 "M1": ("3. Sales & marketing", "M1 Paid ads", "Discretionary", "o_saas (IG ads)"),
 "M2": ("3. Sales & marketing", "M2 Brand events, PR & tickets", "Discretionary", "(not in model)"),
 "M3": ("3. Sales & marketing", "M3 Merchandise & brand materials", "Discretionary", "(not in model)"),
 "S1": ("4. Software & subscriptions", "S1 Software & subscriptions", "Fixed", "o_saas"),
 "O1": ("5. Office & facilities", "O1 Office rent", "Fixed", "o_office (rent)"),
 "O2": ("5. Office & facilities", "O2 Utilities, internet & phone", "Fixed", "o_office (electricity)"),
 "O3": ("5. Office & facilities", "O3 Office supplies & meals", "Fixed", "o_office (meals)"),
 "A1": ("6. One-off assets & fit-out", "A1 Furniture, equipment & fit-out", "One-off", "(not in model)"),
 "T1": ("7. Team & capability", "T1 Team planning (Raker)", "Discretionary", "(not in model)"),
 "T2": ("7. Team & capability", "T2 Training & capability building", "Discretionary", "cert_cost"),
 "T3": ("7. Team & capability", "T3 Strategy & program development", "Discretionary", "(not in model)"),
 "G1": ("8. General & admin", "G1 Non-program travel & allowances", "Discretionary", "sales_travel"),
 "U1": ("9. Unclear - confirm", "U1 Unlabelled / unclear", "Unknown", "-"),
}

FOUNDERS = re.compile(r"\b(riskia|kia|galih)\b", re.I)
STAFF = re.compile(r"\b(desya|vania|rana|azka|dzakki|amel|ame|felis|alya|nina)\b|admin bulanan|marketing bulanan|social media|videografer", re.I)

def rule(month, row, cell, item, prog, detail):
    s = item.lower()
    # explicit overrides first (cell-level judgement calls)
    ov = OVERRIDES.get((month, cell)) or OVERRIDES.get((month, row))
    if ov: return ov
    if prog.startswith("Raker"): return "T1"
    if prog.startswith("Art therapy"): return "T2"
    if prog.startswith("Roadmap Teman Journey"): return "T3"
    if prog.startswith("Internal - intern"): return "T2"
    if prog.startswith("Metro TV"): return "M2"
    if prog.startswith("Halloween"): return "M2" if "banner" not in s else "M3"
    if "coreitera" in s or "asesmen bi" in s or "paket asesmen" in s: return "D5"
    if "komisi" in s: return "D8"
    if re.search(r"tiket|pesawat|whoosh|kereta|akomodasi|penginapan|makan|gofood|cemilan|snack|transport|oleh|obat|sate|soto|dakken|sei sapi|uang jalan|reimburse", s) or detail == "transport/reimburse":
        return "D6" if prog not in ("Company overhead",) else "G1"
    if re.search(r"\batk\b|booklet|cano|alat dan bahan|nametag|baju|merch|banner", s):
        return "D7" if prog != "Company overhead" else "M3"
    if prog == "B2C counseling" or prog.startswith("Telering") or "konseling" in s or "profit sharing" in s:
        return "D4"
    if prog != "Company overhead" and (re.search(r"laporan|intake|rubrik|review|penjurian", s) or "Penjurian" in prog): return "D3"
    if prog != "Company overhead":
        if re.search(r"co-?fasil|cofasil|dokumentasi|project manager|program manager|koor|admin project|pic asesmen|swap|bonus rizkita", s): return "D2"
        return "D1"
    # overhead
    if re.search(r"ads", s): return "M1"
    if re.search(r"zoom|canva|capcut|claude|workspace|gsuite|linktree", s): return "S1"
    if "sewa kantor" in s: return "O1"
    if re.search(r"wifi|listrik|pulsa", s): return "O2"
    if "konsumsi" in s: return "O3"
    if re.search(r"\bac\b|sofa|lampu|paving|taplak|rak |speaker|meja|kursi", s): return "A1"
    if re.search(r"direktur|eksekutif", s) or re.fullmatch(r"(gaji )?(riskia( ramadhina)?|kia)", s.strip()): return "P1"
    if s.strip() in ("azka", "bilqisty", "reza") and prog == "Company overhead" and month.startswith("2026-0") and row <= 6: return "P3"
    if STAFF.search(s) or re.search(r"gaji|bonus|tunjangan|fee - desya|researcher", s): return "P2"
    return "U1"

OVERRIDES = {
 ("2025-07", 25): "U1",   # 3,121,000 with no label in the overhead block
 ("2025-10", 30): "D4",   # 200,000 with no label under Konseling
 ("2026-01", 24): "U1",   # "Modal - LINK DRIVE" 3,000,000 - purpose unclear
 ("2026-02", 20): "M1",   # Link Meta Ads
 ("2026-04", 17): "M2",   # Manager Fest x 5 tickets
 ("2026-04", 5): "D4",    # psychologist letter (surat keluar), 70% share
 ("2026-04", 8): "D2",    # EVENT - TDW 1 prep fee (design / coordination)
 ("2026-04", 7): "P2", ("2026-05", 25): "P2",   # Desya day-rate pay
 ("2025-09", 64): "M3",   # Kaos Teman Journey
 ("2025-08", 33): "M3",   # Baju dinas (team uniforms)
 ("2025-09", 60): "P2",   # Felis graphic designer
 ("2026-08", 53): "G1",   # Tiket dinas SG-JKT
 ("2026-08", 56): "M3",   # Banner
 ("2025-08", 30): "D7",   # Faxtor (vendor) under Penjurian - confirm
 ("2025-07", "B7"): "D1", ("2025-07", "C7"): "D6", ("2025-07", "C8"): "D6",
 ("2025-09", 28): "D1", ("2025-09", 29): "D1", ("2025-09", 42): "D1", ("2025-09", 43): "D1",
 ("2025-12", 9): "D2",    # "Kia Program Manager" fee for Sibolga
 ("2026-06", 8): "D5",    # Partnership CoreItera share of Telering
 ("2026-06", 41): "D7",
 ("2025-08", 13): "D6", ("2025-08", 16): "D6", ("2025-08", 18): "D6",  # small reimbursements next to fees
 ("2026-08", 43): "D6",
 ("2026-11", 28): "D1", ("2026-11", 29): "D1",
}

# Lines in the raw file that look like the same payment entered twice. Kept in totals, flagged for review.
DUP_SUSPECT = {("2026-04", 15): "Same as April row 4 (Ghaisa 2 x 168,000) - may be entered twice",
               ("2026-08", 52): "Banner 135k: raw file left it out of the total; may be the same banner as Halloween (Nov)"}

CONFIRM = {
 ("2025-08", "B30"): "Faxtor: vendor under Penjurian - confirm what was bought",
 ("2025-07", "C7"): "Large travel reimbursement (14.4M) for one person - confirm it covers the whole team",
 ("2026-09", "D25"): "Flights Batam-Pekanbaru-Jakarta 11.7M - confirm if BI reimburses",
 ("2026-06", "B8"): "Coreitera share of Telering - intercompany",
 ("2026-11", "C38"): "Added: paid by company debit card, raw file shows 0",
 ("2026-11", "C39"): "Added: paid by company debit card, raw file shows 0",
 ("2026-11", "C43"): "Added: paid by company debit card, raw file shows 0",
 ("2025-07", "B11"): "Raw file shows 2,550,000 next to it (15% less): fee may be paid net of tax withholding",
 ("2025-07", "B10"): "Fee written as 5,000,000 less 15%: tax withholding? No tax line exists anywhere",
 ("2025-11", "B22"): "Payee list on the right shows 8,000,000 transferred, not 10,000,000",
}

def payee_type(item, cat):
    s = item.lower()
    if "direktur" in s: return "Founder"
    if cat == "D5": return "Intercompany (Coreitera)"
    if FOUNDERS.search(s): return "Founder"
    if cat == "P3": return "Intern"
    if cat in ("P2",) or (STAFF.search(s) and cat.startswith(("D", "P"))): return "Staff"
    if cat.startswith(("D1", "D2", "D3", "D4")): return "Freelance professional"
    if cat in ("S1", "O1", "O2", "O3", "A1", "M1", "M3", "D6", "D7", "T1", "G1"): return "Vendor"
    return "Other / unclear"

FUNC = {"D": "Delivery", "P": None, "M": "Sales & marketing", "S": "Operations & admin", "O": "Operations & admin",
        "A": "Operations & admin", "T": "Product & capability", "G": "Operations & admin", "U": "Unclear"}

def function_of(cat, item):
    if cat == "P1": return "Leadership"
    if cat in ("P2", "P3"):
        s = item.lower()
        if re.search(r"marketing|desya|social|videograf|felis|azka|dzakki", s): return "Sales & marketing"
        if re.search(r"researcher|alya", s): return "Product & capability"
        return "Operations & admin"
    return FUNC[cat[0]]

def fronted(status):
    m = re.search(r"ditalang(?:in)?\s+([A-Za-z]+(?: dan [A-Za-z]+)?)", status, re.I)   # "dibayar debit Teman Journey" = company card, not a person
    if not m: return ""
    who = m.group(1).title()
    return {"Kia": "Riskia (Kia)", "Riskia": "Riskia (Kia)"}.get(who, who)

rows = list(csv.DictReader(open(IN)))
out = []
for r in rows:
    month, row = r["month"], int(re.sub(r"\D", "", r["cell"]))
    prog, client = program_of(month, row)
    item = re.sub(r"\s+-\s+\d+\.0$", "", r["item"]).replace("RamadhinaRiskia", "")
    status = re.sub(r"\b\d{6,}\b", "[acct removed]", r["status"])   # never carry bank account numbers
    status = re.sub(r"\s*\b\d{7,}(\.\d+)?$", "", status).strip()
    cat = rule(month, row, r["cell"], item, prog, r["detail"])
    grp, sub, beh, model = CAT[cat]
    flags = []
    if (month, row) in DUP_SUSPECT: flags.append(DUP_SUSPECT[(month, row)])
    if cat == "U1": flags.append("No clear label - confirm purpose")
    if "confirm" in prog: flags.append("Program name unclear")
    if re.search(r"belum dibayar|belum dibayarkan", status, re.I): flags.append("Not yet paid at time of entry")
    pt = payee_type(item, cat)
    if cat in ("D1", "D2", "D3", "D4") and pt == "Founder": flags.append("Founder paid a delivery fee on top of salary")
    if cat in ("D1", "D2", "D3", "D4") and pt == "Staff": flags.append("Staff paid a delivery fee on top of monthly pay")
    if (month, r["cell"]) in CONFIRM: flags.append(CONFIRM[(month, r["cell"])])
    out.append(dict(source_tab=r["tab"], source_cell=r["cell"], month=month, year=month[:4], program=prog,
                    client_type=client, item=item, amount_rp=round(float(r["amount"])), category_code=cat,
                    nature_group=grp, sub_category=sub, function=function_of(cat, item), cost_behaviour=beh,
                    payee_type=payee_type(item, cat), fronted_by=fronted(status), model_line_v15=model,
                    raw_note=status, flags="; ".join(flags)))

with open(OUT, "w", newline="") as fh:
    w = csv.DictWriter(fh, fieldnames=list(out[0].keys())); w.writeheader(); w.writerows(out)
from collections import Counter
c = Counter(); 
for o in out: c[o["sub_category"]] += o["amount_rp"]
for k in sorted(c): print(f"{k:50s} {c[k]:>14,.0f}")
print("TOTAL", f"{sum(c.values()):,.0f}", "lines", len(out))
