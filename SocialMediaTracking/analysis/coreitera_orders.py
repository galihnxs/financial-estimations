"""Coreitera assessment orders (Career Compass) that Teman Journey brought in, Dec 2025 to Jun 2026.

Reads the confidential income recap in place and drops names and emails at load. Telering and Bank Indonesia
orders are B2B deals, not Instagram or event demand, so they are left out. Internal test orders (open beta,
admin grants, site build) are left out too. An order counts once Payment Status is 'paid'.

Source buckets (TJ_SOURCE):
- Career Reading di Mamaya (Jan): event invoices from 22 to 31 Jan 2026 ('career reading', 'mamaya' or the
  22 Jan Career Compass promo). The 31 Jan Career Reading was held at Warung Mamaya, as in content.py.
- Career Reading 1-on-1 (Feb-Apr): the other event invoices. Assumption to confirm: TJ posted Career Reading
  1-on-1 promos on 7 Mar and 12 Apr and no other assessment event in that window.
- Organik TJ: 'B2C - Organic' and 'B2C - Referral'. The founder confirmed most organic buyers come from TJ.
- Iklan (Jan-Mar): 'B2C - Ads'. TJ boosted Career Compass posts on 15, 24 and 27 Jan; not confirmed that no
  Coreitera-only ad ran.
"""
import pathlib, re, sys
import pandas as pd

RAW = pathlib.Path(__file__).resolve().parent.parent / "raw" / "_confidential" / "CoreItera_Income_Recap_2026-11-25.xlsx"
EXCLUDE = r"telering|bank indonesia|\bbi\b"


def load():
    d = pd.read_excel(RAW).drop(columns=["User Email", "User Name"])
    d["note"] = d.Notes.fillna("").str.lower()
    d["date"] = pd.to_datetime(d["Created At"])
    d["paid"] = d["Payment Status"].eq("paid")
    d["package"] = d.Package.fillna("").str.split(":").str[0]
    return d


def source(r):
    if re.search(EXCLUDE, r.note): return None
    t = r["Transaction Type"] if isinstance(r["Transaction Type"], str) else ""
    if t.startswith("B2B") or "open beta" in r.note: return None
    jan = pd.notna(r.date) and r.date < pd.Timestamp("2026-02-01")
    if t == "B2C - Event" or "career reading" in r.note or "mamaya" in r.note:
        return "Career Reading di Mamaya (Jan)" if jan else "Career Reading 1-on-1 (Feb-Apr)"
    if t in ("B2C - Organic", "B2C - Referral"): return "Organik TJ"
    if t == "B2C - Ads": return "Iklan (Jan-Mar)"
    return "Tanpa label"


def orders():
    d = load(); d["src"] = d.apply(source, axis=1)
    return d[d.src.notna()]


def summary():
    d = orders(); p = d[d.paid]
    g = p.groupby("src").agg(orders=("paid", "size"), paid_idr=("Real Paid Amount", "sum"),
                             to_coreitera=("Paid to CoreItera", "sum"), to_tj=("Paid to TJ", "sum"),
                             to_psych=("Paid to Psychologist", "sum"), first=("date", "min"), last=("date", "max"))
    g["not_paid"] = d[~d.paid].groupby("src").size().reindex(g.index).fillna(0).astype(int)
    g["complete"] = p[p.package.eq("Complete")].groupby("src").size().reindex(g.index).fillna(0).astype(int)
    return g.sort_values("orders", ascending=False), d


if __name__ == "__main__":
    g, d = summary()
    pd.set_option("display.width", 220)
    print(g.to_string()); print("\nTotal paid orders", int(g.orders.sum()), "| paid Rp", int(g.paid_idr.sum()),
                                 "| to Coreitera Rp", int(g.to_coreitera.sum()), "| to TJ Rp", int(g.to_tj.sum()))
    p = d[d.paid]
    print("\nPaid orders by month x source"); print(p.pivot_table(index=p.date.dt.to_period("M"), columns="src", values="paid", aggfunc="size", fill_value=0))
    print("\nPrice points (paid)"); print(p.groupby(["src", "package", "Real Paid Amount"]).size())
    x = load(); x["src"] = x.apply(source, axis=1)
    print("\nExcluded rows:", x.src.isna().sum(), "| of which Telering/BI:", x.note.str.contains(EXCLUDE).sum())
