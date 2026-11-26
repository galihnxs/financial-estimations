"""Organic vs boosted growth and an unfollow estimate.
Boost proxy: a post with reach >= 5,000 is treated as boosted (the post export has no organic/paid split per post).
Followers and unfollows: Instagram data download (24 Nov 2026). Aggregates are in raw/; usernames stay in raw/_confidential/.
Note: the 'Instagram followers' figure in the Business Suite Audience export (563/567) is NOT the follower count."""
import sys, pathlib, io, re; sys.path.insert(0, str(pathlib.Path(__file__).parent))
import pandas as pd
from load import load
RAW = pathlib.Path(__file__).resolve().parents[1] / "raw"
BOOST = 5000

def join_months():
    """Current followers by the month they followed (survivors only: people who later unfollowed are not in the list)."""
    return pd.read_csv(RAW / "IG_followers_by_join_month_2026-11-24.csv")

def account_insights():
    a = pd.read_csv(RAW / "IG_account_insights_2026-08-26_2026-11-23.csv")
    return dict(zip(a.metric + " [" + a.block + "]", a.value))

def followers():
    """Business Suite Audience export value (not the real follower count; kept for reference)."""
    out = {}
    for f in sorted(RAW.glob("IG_audience_*.csv")):
        txt = f.read_text(encoding="utf-16")
        m = re.search(r'FOLLOW,UNIQUE_USERS"\s*"(\d+)"', txt)
        if m: out[f.stem.split("_")[2]] = int(m.group(1))
    return pd.Series(out, name="followers")

def daily_follows():
    f = RAW / "IG_audience_2026-10-17_daily-follows.csv"
    txt = f.read_text(encoding="utf-16").split('"Follows"')[1]
    d = pd.read_csv(io.StringIO(txt.strip()))
    d["Date"] = pd.to_datetime(d.Date); return d.rename(columns={"Date": "date", "Primary": "follows"})

def quarterly():
    d = load(); d["kind"] = (d.reach >= BOOST).map({True: "boosted", False: "organic"})
    g = d.groupby(["quarter", "kind"]).agg(posts=("reach", "size"), reach=("reach", "sum"), follows=("follows", "sum")).unstack(fill_value=0)
    return g

if __name__ == "__main__":
    q = quarterly(); print(q)
    print(join_months().tail(14).to_string())
    a = account_insights()
    f, u = int(a["Mengikuti [audience_insights]"].replace(".", "")), int(a["Berhenti mengikuti [audience_insights]"])
    print(f"26 Aug-23 Nov: followers {a['Pengikut [audience_insights]']}, follows {f}, unfollows {u}, unfollow/follow {u/f:.0%}")
