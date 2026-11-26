"""Chat attribution with ad spend controlled, and multiple-testing correction.

The deck's first chat read (content.chat_lift) compares IG chats on post days 0-2 with the month's daily average.
Paid ads run on many of the same days, so a content group can look strong only because ads were live. Here each
day of 2026 is one row: IG chats ~ content group posted in the last 0-2 days + ad spend (same day and 2 days
before, log) + month + weekday, negative binomial with robust errors. The group's rate ratio is its chat lift with
ads, season and weekday held equal. Benjamini-Hochberg q-values are computed across every group tested in one run.
Run: python -I chat_model.py
"""
import re
import numpy as np, pandas as pd
import content as c, ads

DAYS = pd.date_range("2026-01-01", "2026-11-21")


def daily_frame():
    ch = c.ig_chats()                                   # DM prospects + lead tracker (content.CHAT_SOURCE)
    y = ch.groupby(ch).size().reindex(DAYS, fill_value=0)
    s = ads.spend(); s = s[~s.topup]
    sp = s.groupby(s.date.dt.normalize()).amount.sum().reindex(pd.date_range("2025-12-25", DAYS[-1]), fill_value=0)
    ad3 = sp.rolling(3).sum().reindex(DAYS)            # spend today and the 2 days before (simple ad-stock)
    st = c.stories(); st = st.groupby("date").size().reindex(DAYS, fill_value=0)
    return pd.DataFrame({"chats": y.values, "lad": np.log1p(ad3.values / 1000), "story": (st.values > 0).astype(int),
                         "month": DAYS.to_period("M").astype(str), "wd": DAYS.dayofweek.astype(str)}, index=DAYS)


def window(dates):
    """1 on days 0-2 after any of the given post dates."""
    on = pd.Series(0, index=DAYS)
    for t in pd.DatetimeIndex(pd.to_datetime(dates)).normalize():
        on.loc[t:t + pd.Timedelta(days=2)] = 1
    return on.values


def fit(df, col):
    import statsmodels.formula.api as smf, statsmodels.api as sm
    m = smf.glm(f"chats ~ {col} + anypost + lad + C(month) + C(wd)", data=df,
                family=sm.families.NegativeBinomial(alpha=0.5)).fit(cov_type="HC1")
    ci = np.exp(m.conf_int().loc[col].values)
    return np.exp(m.params[col]), m.pvalues[col], np.exp(m.params["lad"]), ci


def bh(p):
    p = np.asarray(p, float); n = len(p); o = np.argsort(p); q = np.empty(n)
    q[o] = np.minimum.accumulate((p[o] * n / np.arange(1, n + 1))[::-1])[::-1]
    return np.minimum(q, 1)


def groups(d):
    t = d.caption.fillna("").map(c._text); op = d.caption.map(c.opening)
    g = {f"format: {k}": d.type.eq(k) for k in ["Reel", "Carousel", "Gambar"]}
    g.update({f"topik: {k}": d.topic.eq(k) for k in d.topic.unique()})
    g.update({f"pembuka: {k}": op.eq(k) for k in op.unique()})
    g.update({f"kata: {k}": t.str.contains(p) for k, p in c.KEYWORD_FAMILIES.items()})
    g.update({f"kata tunggal: {w}": t.str.contains(rf"\b{w}\b") for w in ["burnout", "cerita", "sesi", "komunitas", "kerja", "cemas"]})
    g.update({f"tugas: {k}": d.job.eq(k) for k in d.job.unique()})
    return g


def run():
    d = c.posts(); d = d[(d.date >= DAYS[0]) & (d.date <= DAYS[-1])]
    df = daily_frame(); df["anypost"] = window(d.date)
    rows = []
    for name, m in groups(d).items():
        m = np.asarray(m)
        if m.sum() < 5: continue
        df["g"] = window(d.date[m])
        rr, p, ad, ci = fit(df, "g")
        rows.append({"group": name, "posts_2026": int(m.sum()), "chat_rr_ads_held": rr, "lo": ci[0], "hi": ci[1], "p": p})
    rr, p, ad, ci = fit(df, "story")
    rows.append({"group": "stories hari itu", "posts_2026": int(df.story.sum()), "chat_rr_ads_held": rr, "lo": ci[0], "hi": ci[1], "p": p})
    out = pd.DataFrame(rows).set_index("group"); out["q_bh"] = bh(out.p)
    return out.sort_values("p"), ad


if __name__ == "__main__":
    pd.set_option("display.width", 200)
    t, ad = run()
    print(f"Ad spend effect: chats x{ad:.2f} per 1-unit rise in log(1 + spend over 3 days / Rp1k)")
    print(t.round(3).to_string())
