"""Monthly spend vs counseling leads, forms and follows. Aggregates only: the leads file holds personal data
and is read in place (CoreItera-Strategy/), never copied here. Run: python -I funnel.py"""
import sys, pathlib; sys.path.insert(0, str(pathlib.Path(__file__).parent))
import pandas as pd
from ads import spend
from load import load
pd.set_option("display.width", 250)
LEADS = pathlib.Path(__file__).resolve().parents[2] / "CoreItera-Strategy" / "Dokumen Rekapitulasi LEADS Marketing.xlsx"

def leads():
    L = pd.read_excel(LEADS, sheet_name="Leads", header=2)
    L.columns = ["no", "date", "name", "account", "source", "campaign", "form", "check"]
    L["date"] = pd.to_datetime(L.date, errors="coerce")
    L = L[L.date.notna()].drop(columns=["name", "account"])
    L["month"] = L.date.dt.to_period("M")
    return L

if __name__ == "__main__":
    c = spend(); c = c[~c.topup]; L = leads(); ig = L[L.source.eq("Instagram")]
    t = pd.DataFrame({"spend": c.groupby("month").amount.sum(), "leads_all": L.groupby("month").size(),
                      "leads_ig": ig.groupby("month").size(), "forms_ig": ig[ig.form.eq("Ya")].groupby("month").size(),
                      "follows": load().groupby("month").follows.sum()}).loc["2026-01":"2026-11"].fillna(0)
    t.loc["Total"] = t.sum()
    for k, col in [("per_ig_lead", "leads_ig"), ("per_ig_form", "forms_ig"), ("per_follow", "follows")]:
        t["spend_" + k] = (t.spend / t[col].replace(0, float("nan"))).round(0)
    print(t.to_string())
    print("\nLeads with campaign blank:", f"{L.campaign.isna().mean():.0%}")
    print(L.groupby(L.source.fillna("(blank)")).agg(leads=("no", "size"), forms=("form", lambda x: (x == "Ya").sum())))
    print(L[L.campaign.notna()].groupby("campaign").agg(leads=("no", "size"), forms=("form", lambda x: (x == "Ya").sum())))
