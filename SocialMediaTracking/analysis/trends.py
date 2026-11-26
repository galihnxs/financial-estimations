"""Print the trend tables used in ../README.md. Run: python -I trends.py"""
import sys, pathlib; sys.path.insert(0, str(pathlib.Path(__file__).parent))
import pandas as pd
from load import load
pd.set_option("display.width", 250); pd.set_option("display.max_columns", 30)

def agg(x):
    r = x.reach.sum() or 1
    return pd.Series({"posts": len(x), "reels_share": (x.type == "Reel").mean(),
        "reach_median": x.reach.median(), "big_reach_posts": (x.reach >= 5000).sum(),
        "follows": x.follows.sum(), "follows_per_1k_reach": x.follows.sum() / r * 1000,
        "saves_shares_per_1k_reach": x.saves_shares.sum() / r * 1000})

d = load()
print("== By quarter"); print(d.groupby("quarter")[d.columns].apply(agg).round(1))
s = d[d.published >= "2025-12-31"]
print("\n== 2026 by format"); print(s.groupby("type", group_keys=True)[s.columns].apply(agg).round(1))
print("\n== 2026 by theme (keyword proxy, see load.py)"); print(s.groupby("theme")[s.columns].apply(agg).round(1))
