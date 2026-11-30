"""
Step 1: pull every expense line out of the raw monthly workbook ("Teman Journey.xlsx").

The raw file has one tab per month. Each tab has an itemised list on the left (the ledger we use) and a
payee transfer list on the right (the same money regrouped by person; we ignore it to avoid double counting).
Bank account numbers on the right are never read.

Run:  python3 ExpenditureAnalysis/analysis/extract.py "<path to Teman Journey.xlsx>"
Out:  ExpenditureAnalysis/output/lines_raw.csv
"""
import csv, sys, re, os
import openpyxl

SRC = sys.argv[1] if len(sys.argv) > 1 else os.path.expanduser("~/Downloads/Teman Journey.xlsx")
OUT = os.path.join(os.path.dirname(__file__), "..", "output", "lines_raw.csv")

# tab -> (month, layout, first row, last row). Last row cuts off template blocks copied from earlier months.
TABS = {
    "Juli":           ("2025-07", "old", 3, 25),
    "Agustus":        ("2025-08", "old", 3, 35),
    "September":      ("2025-09", "old", 3, 66),
    "Oktober":        ("2025-10", "old", 3, 39),
    "November":       ("2025-11", "old", 3, 28),
    "Desember":       ("2025-12", "old", 3, 43),
    "Januari":        ("2026-01", "old", 3, 35),
    "Februari":       ("2026-02", "old", 3, 23),
    "Maret":          ("2026-03", "old", 3, 22),
    "April":          ("2026-04", "old", 3, 17),
    "Mei":            ("2026-05", "old", 3, 35),
    "Juni":           ("2026-06", "old", 3, 51),
    "Agustus26":      ("2026-08", "new", 3, 58),
    "September 2026": ("2026-09", "new", 3, 51),   # rows 55-62 repeat August's Zoom/AC/Director block
    "Oktober 2026":   ("2026-10", "new", 3, 26),   # rows 46-66 are leftovers copied from September
    "November 2026":  ("2026-11", "nov", 4, 67),   # rows 87-107 are leftovers copied from September
}

def num(v):
    if v is None or isinstance(v, bool): return None
    if isinstance(v, (int, float)): return float(v)
    s = str(v).strip()
    if re.fullmatch(r"\d{1,3}(\.\d{3})+", s): return float(s.replace(".", ""))  # "4.000.000" stored as text
    return None

def is_sum(cell_f):
    return isinstance(cell_f, str) and cell_f.upper().startswith("=SUM")

wb = openpyxl.load_workbook(SRC, data_only=True)
wf = openpyxl.load_workbook(SRC, data_only=False)
rows = []
for tab, (month, layout, r0, r1) in TABS.items():
    ws, fs = wb[tab], wf[tab]
    section, last_name = "", ""
    for r in range(r0, r1 + 1):
        g = lambda c: ws[f"{c}{r}"].value
        f = lambda c: fs[f"{c}{r}"].value
        if layout == "old":
            a, b, c_, d = g("A"), g("B"), g("C"), g("D")
            amts = []
            if num(b) is not None and not is_sum(f("B")): amts.append(("B", num(b), "fee"))
            if num(c_) is not None and not is_sum(f("C")): amts.append(("C", num(c_), "transport/reimburse"))
            # Sep 2025 keeps item text in B and amount in D
            if isinstance(b, str) and num(d) is not None: amts.append(("D", num(d), ""))
            label = a if isinstance(a, str) else (b if isinstance(b, str) else "")
            if isinstance(a, str) and not amts:
                section = a.strip(); continue
            for col, v, kind in amts:
                if not v: continue
                item = label if label else last_name
                if col == "D" and isinstance(b, str): item = b
                rows.append(dict(tab=tab, cell=f"{col}{r}", month=month, section=section, item=str(item).strip(),
                                 detail=kind, amount=v, status=""))
            if isinstance(a, str): last_name = a
        else:
            if layout == "new":
                a, item, amt_c, note = g("A"), g("C"), "D", " ".join(str(x) for x in (g("E"), g("F")) if x)
                if g("B") and isinstance(g("B"), str) and not re.search(r"agustus|september|juli", g("B"), re.I):
                    item = f"{item} ({g('B')})" if item else g("B")
            else:  # November 2026: A name/category, D item, E amount
                a, item, amt_c, note = g("A"), g("D"), "E", " ".join(str(x) for x in (g("F"), g("G")) if x)
            v = num(g(amt_c))
            if is_sum(f(amt_c)) or (a is None and item is None): continue
            if v is None and isinstance(a, str):
                section = a.strip(); continue
            if not v: continue
            label = " - ".join(str(x).strip() for x in (a, item) if x)
            if "PROFIT SHARING" in section.upper():   # counseling client names are confidential: keep psychologist + mode only
                mode = re.search(r"\((online|offline)\)", str(item or ""), re.I)
                label = f"{str(a).strip()} - client session" + (f" ({mode.group(1).lower()})" if mode else "")
            rows.append(dict(tab=tab, cell=f"{amt_c}{r}", month=month, section=section, item=label,
                             detail="" if "PROFIT SHARING" in section.upper() else (str(g("B") or "") if layout == "new" else ""),
                             amount=v, status=re.sub(r"\b\d{6,}\b", "[acct removed]", note)))

# Real costs the raw tabs record outside the amount column (found in the cell-by-cell audit).
# (tab, cell, month, section, item, amount, note)
EXTRA = [
    ("November 2026", "C38", "2026-11", "TUBAN", "Penginapan Najmuddin (2 nights)", 580000 * 2,
     "dibayar debit Teman Journey; raw amount column shows 0"),
    ("November 2026", "C39", "2026-11", "TUBAN", "Penginapan Riskia (day 1)", 580000,
     "dibayar debit Teman Journey; raw amount column shows 0"),
    ("November 2026", "C43", "2026-11", "TUBAN", "Penginapan Oktavia Wuri", 580000,
     "dibayar debit Teman Journey; raw amount column shows 0"),
    ("Agustus26", "E52", "2026-08", "OPERASIONAL", "Banner (second entry)", 135000,
     "SUDAH LUNAS; amount typed in the note column, not counted by the raw SUM"),
]
for tab, cell, month, section, item, amt, note in EXTRA:
    rows.append(dict(tab=tab, cell=cell, month=month, section=section, item=item, detail="", amount=float(amt), status=note))

os.makedirs(os.path.dirname(OUT), exist_ok=True)
with open(OUT, "w", newline="") as fh:
    w = csv.DictWriter(fh, fieldnames=list(rows[0].keys())); w.writeheader(); w.writerows(rows)
print(len(rows), "lines;", f"total Rp{sum(x['amount'] for x in rows):,.0f}")
