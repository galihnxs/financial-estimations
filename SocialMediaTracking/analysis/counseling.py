"""De-identified read of the counseling admin tracker (Oct 2026 onward) and the session ledger.
Source files live in raw/_confidential/ (git-ignored). Names are replaced by a client number before any output."""
import pathlib, pandas as pd
CONF = pathlib.Path(__file__).resolve().parents[1] / "raw" / "_confidential"
pd.set_option("display.width", 250)

def rp(x):
    x = str(x).replace("Rp", "").replace(",", "").strip()
    return float(x) if x.lstrip("-").replace(".", "").isdigit() else float("nan")

def tracker():
    raw = pd.read_csv(CONF / "Counseling_tracker_SOP_admin_v2-1.csv", header=None, skiprows=4)  # 4 records: title, note, phase row, multi-line header
    cols = ["client", "registrant", "relation", "month", "pay_date", "origin", "source", "psychologist", "service",
            "format", "session_date", "session_time", "f1_form", "f1_schedule", "f1_screening_150k", "f2_life_form",
            "f3_full_payment", "f3_room", "f4_form_to_psy", "f4_reminder", "f4_done", "f5_feedback", "f5_google_review",
            "f5_soap", "follow_up", "price", "psy_fee", "tj_share", "admin_fee", "total_due", "dp_paid", "balance",
            "total_paid", "position", "progress", "status"]
    t = raw.iloc[:, :len(cols)]; t.columns = cols
    t = t[t.client.notna() & t.client.astype(str).str.strip().ne("")].copy()
    t["client_id"] = pd.factorize(t.client.astype(str).str.strip().str.lower())[0] + 1
    for c in ["price", "psy_fee", "tj_share", "admin_fee", "total_due", "dp_paid", "total_paid"]:
        t[c] = t[c].map(rp)
    t["paid"] = t.pay_date.notna()
    t["source"] = t.source.astype(str).str.strip().replace({"Google": "Google / Maps", "Google Maps": "Google / Maps"})
    t["name_keys"] = [{k for k in (str(a).strip().lower().split() or [""])[:1] + (str(b).strip().lower().split() or [""])[:1] if k}
                      for a, b in zip(t.client, t.registrant)]
    t["session_date"] = pd.to_datetime(t.session_date, format="%d/%m/%Y", errors="coerce")
    return t.drop(columns=["client", "registrant"])

MONTHS = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"]

def sessions():
    """All month sheets of the 2026 session ledger. The sheet tab is used as the month: some rows carry a
    wrong month label or date (e.g. July rows on the August sheet)."""
    xl = pd.read_excel(CONF / "Counseling_sessions_2026.xlsx", sheet_name=None)
    out = []
    for m, df in xl.items():
        if df.empty or "Nama Klien" not in df.columns: continue
        df = df.loc[:, ~df.columns.duplicated()]
        df = df[df["Nama Klien"].notna()].copy()
        df["sheet_month"] = MONTHS.index(m) + 1
        df["client_key"] = df["Nama Klien"].astype(str).str.strip().str.lower()
        out.append(df)
    s = pd.concat(out, ignore_index=True)
    s["client_id"] = pd.factorize(s.client_key)[0] + 1
    s = s.rename(columns={"Nama Psikolog": "psychologist", "Kategori Konseling": "category", "Offline/Online": "format",
                          "Diskon": "discount", "Admin": "admin_fee", "Nilai Transaksi": "value", "Total": "total"})
    for c in ["admin_fee", "value", "total"]:
        s[c] = pd.to_numeric(s[c], errors="coerce").fillna(0)
    s["category"] = s.category.fillna(s.discount).astype(str).str.strip()
    s["paid"] = s.total > 0
    s["name_key"] = s.client_key.str.split().str[0]
    s["session_date"] = pd.to_datetime(s["Tanggal Konseling"], errors="coerce")
    return s[["sheet_month", "client_id", "name_key", "session_date", "psychologist", "category", "format", "discount", "admin_fee", "value", "total", "paid"]]

def combined():
    """One session list for 2026: ledger rows (Jan to Oct) plus tracker rows (Oct onward).
    A ledger row is dropped when the tracker has the same first name with the same session date
    (all 4 October ledger rows are such duplicates). Revenue = service price, admin fee excluded.
    TJ share comes from the tracker; for ledger rows it is estimated at 40% of price (the current split)."""
    t, s = tracker(), sessions()
    dup = [any(r.name_key in k and r.session_date == d for k, d in zip(t.name_keys, t.session_date)) for r in s.itertuples()]
    s = s[~pd.Series(dup, index=s.index)]
    led = pd.DataFrame({"month": s.sheet_month, "key": s.name_key, "service": s.category, "format": s.format.str.lower(),
                        "price": s.value.where(s.value > 0, s.total), "paid": s.paid, "source": "not recorded", "file": "ledger"})
    led["tj_share"] = led.price * 0.4
    trk = pd.DataFrame({"month": t.month.str.strip().map(lambda m: MONTHS.index(m) + 1), "key": [sorted(k)[0] for k in t.name_keys],
                        "service": t.service, "format": t.format.str.lower(), "price": t.price.where(t.paid, 0),
                        "tj_share": t.tj_share.where(t.paid, 0), "paid": t.paid, "source": t.source, "file": "tracker"})
    c = pd.concat([led, trk], ignore_index=True)
    c["client_id"] = pd.factorize(c.key)[0] + 1   # first-name match across both files
    # B2B sessions paid by a company (EAP vouchers such as BI KPw Sibolga) are not B2C counseling
    c["segment"] = ["B2B" if "voucher" in d else "B2C" for d in
                    list(s.discount.fillna("").astype(str).str.lower()) + [""] * len(trk)]
    return c.drop(columns="key")

def b2c():
    """B2C counseling: individuals paying for themselves. This is the view reported as 'B2C counseling'."""
    c = combined()
    return c[c.segment == "B2C"]

if __name__ == "__main__":
    t = tracker()
    print(f"Tracker rows {len(t)}, distinct clients {t.client_id.nunique()}, paid rows {t.paid.sum()}")
    print("\n== Source -> paid (rows)"); print(pd.crosstab(t.source, t.paid, margins=True))
    print("\n== Service x format"); print(pd.crosstab(t.service, t.format))
    p = t[t.paid]
    print("\n== Money on paid rows"); print(p[["price", "psy_fee", "tj_share", "admin_fee", "total_due", "total_paid"]].describe().round(0))
    print("TJ share / price:", (p.tj_share / p.price).round(2).value_counts().to_dict())
    print("Sessions per client:", t[t.paid].groupby("client_id").size().value_counts().to_dict())
    print("\n== Paid but checklist says Tuntas while total_paid < total_due")
    print(p[(p.total_paid < p.total_due)][["client_id", "service", "total_due", "dp_paid", "total_paid", "position"]])
    print("\n== Step completion on paid rows (share ✓)")
    steps = [c for c in t.columns if c[:2] in ("f1", "f2", "f3", "f4", "f5")]
    print((p[steps] == "✓").mean().round(2).to_string())
    s = sessions()
    print("\n== Session ledger 2026 (all sheets)"); print(s.to_string())
    g = s.groupby("sheet_month").agg(sessions=("paid", "size"), paid=("paid", "sum"), revenue=("total", "sum"),
                                     clients=("client_id", "nunique"))
    print(g); print("Total:", g.sum().to_dict())
    print("Sessions per client:", s.groupby("client_id").size().value_counts().to_dict())
    print("\nB2B rows taken out of B2C:", combined().segment.value_counts().to_dict())
    c = b2c()
    print("\n== B2C counseling 2026 (ledger + tracker, October duplicates removed)")
    g = c.groupby("month").agg(rows=("paid", "size"), paid=("paid", "sum"), revenue=("price", "sum"), tj_share=("tj_share", "sum"),
                               clients=("client_id", "nunique"))
    print(g); print("Total:", g.sum().round(0).to_dict(), "| distinct clients", c.client_id.nunique())
    pc = c[c.paid]
    print("Paid sessions per client:", pc.groupby("client_id").size().value_counts().to_dict())
    print("Unpaid rows by file:", c[~c.paid].file.value_counts().to_dict())
    print("Paid by source:", pc.source.value_counts().to_dict())
    print("Paid by service:", pc.service.value_counts().to_dict())
