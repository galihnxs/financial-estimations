"""Monthly Meta ad spend from the billing export, joined with post trends. Run: python -I ads.py"""
import sys, pathlib, csv, io; sys.path.insert(0, str(pathlib.Path(__file__).parent))
import pandas as pd
from load import load
pd.set_option("display.width", 250)
RAW = pathlib.Path(__file__).resolve().parents[1] / "raw" / "Meta_ads_invoice_2025-06-21_2026-11-26.csv"

def spend():
    lines = RAW.read_text(encoding="utf-8-sig").splitlines()
    start = next(i for i, l in enumerate(lines) if l.startswith("Tanggal,ID Transaksi,Deskripsi"))
    rows = []
    for r in csv.reader(lines[start + 1:]):
        if not r or not r[0]: break
        rows.append({"date": pd.to_datetime(r[0], format="%d/%m/%Y"), "desc": r[2],
                     "amount": int(r[3].replace(".", ""))})
    s = pd.DataFrame(rows); s["month"] = s.date.dt.to_period("M")
    # The export mixes two kinds of rows under the same label: prepaid fund top-ups and actual ad charges.
    # Top-ups = round amounts >= Rp150k plus two odd top-ups (848,357 and 279,874). Their sum equals the
    # export's "Total Dana Tambahan" (11,153,231) and the rest equals "Jumlah Total Tagihan" (10,602,818).
    s["topup"] = (s.amount >= 150000) & ((s.amount % 25000 == 0) | s.amount.isin([848357, 279874]))
    assert s[s.topup].amount.sum() == 11153231 and s[~s.topup].amount.sum() == 10602818, "reconciliation failed"
    return s

if __name__ == "__main__":
    s = spend()
    print("Funds added:", s[s.topup].amount.sum(), "| ad charges (spend):", s[~s.topup].amount.sum())
    c = s[~s.topup]
    m = c.groupby("month").agg(spend=("amount", "sum"), charges=("amount", "size"))
    d = load(); d = d[d.published >= "2025-06-01"]
    p = d.groupby("month").agg(posts=("views", "size"), views=("views", "sum"), reach=("reach", "sum"),
                               reach_median=("reach", "median"), big_posts=("reach", lambda x: (x >= 5000).sum()),
                               follows=("follows", "sum"), saves_shares=("saves_shares", "sum"))
    j = p.join(m, how="outer").fillna(0)
    j["spend_per_follow"] = (j.spend / j.follows.replace(0, float("nan"))).round(0)
    print(j.astype({"spend": int}).to_string())
    s26 = c[c.date >= "2026-01-01"].amount.sum()
    print("2026 spend:", s26, "| paid views 1 Jan-24 Nov 2026 (screenshot): 575747 | Rp per 1,000 paid views:", round(s26 / 575747 * 1000))
    print("corr spend vs follows (2026 months):", round(j.loc["2026-01":"2026-11"][["spend", "follows"]].corr().iloc[0, 1], 2))
    print("corr spend vs median reach:", round(j.loc["2026-01":"2026-11"][["spend", "reach_median"]].corr().iloc[0, 1], 2))
