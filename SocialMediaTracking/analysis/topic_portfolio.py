"""Topic portfolio: share of posts vs follow (organic, per reach) and ad-adjusted chat, per NMF cluster, tagger topic,
named-feeling captions and childhood-memory (nostalgia) captions. Feeds the "porsi post vs hasil" deck slide.
Run: python -I topic_portfolio.py
"""
import re, numpy as np, pandas as pd, sys
sys.path.insert(0, ".")
import content as c, chat_model as cm
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.decomposition import NMF
pd.set_option("display.width", 250); pd.set_option("display.max_columns", 30)
d = c.posts().reset_index(drop=True)
# --- NMF clusters on the same posts (same settings as content.topic_model)
import inspect
src = inspect.getsource(c.topic_model); stop = re.search(r'stop = """(.*?)"""', src, re.S).group(1).split()
txt = d.caption.fillna("").map(lambda s: re.sub(r"[^a-z\s]", " ", re.sub(r"https?\S+|@\S+", " ", c._text(s)).replace("#", " ")))
v = TfidfVectorizer(stop_words=stop, min_df=3, max_df=0.4, ngram_range=(1, 2), sublinear_tf=True); X = v.fit_transform(txt)
terms = np.array(v.get_feature_names_out()); nmf = NMF(10, random_state=0, init="nndsvda", max_iter=800); W = nmf.fit_transform(X)
d["nmf"] = W.argmax(1); top = {k: ", ".join(terms[comp.argsort()[::-1][:6]]) for k, comp in enumerate(nmf.components_)}
t = d.caption.fillna("").map(c._text)
d["nostalgia"] = t.str.contains(r"masa kecil|versi kecil|inner ?child|rindu|kenangan|waktu kecil|dulu kita|nostalg|kecilmu|kecilku")
o = (~d.boosted) & (d.reach > 0); base = d.follows[o].sum() / d.reach[o].sum()
# chat: ad-adjusted rate ratio (chat_model) for 2026 posts
df = cm.daily_frame(); d26 = d[(d.date >= cm.DAYS[0]) & (d.date <= cm.DAYS[-1])]; df["anypost"] = cm.window(d26.date)
def row(name, m):
    m = np.asarray(m); mo = m & o.values; m26 = m[d.index.isin(d26.index)]
    r = {"group": name, "posts": int(m.sum()), "post_share": m.mean(), "org_follow_share": d.follows[mo].sum() / d.follows[o].sum(),
         "follow_idx": (d.follows[mo].sum() / max(d.reach[mo].sum(), 1)) / base, "posts26": int(m26.sum())}
    if m26.sum() >= 5:
        df["g"] = cm.window(d26.date[m26]); rr, p, ad, ci = cm.fit(df, "g"); r.update(chat_rr=rr, p_chat=p)
    return r
rows = [row(f"NMF{k}: {top[k]}", d.nmf.eq(k)) for k in range(10)]
rows += [row(f"TOPIC {k}", d.topic.eq(k)) for k in d.topic.unique()]
rows += [row("NOSTALGIA (masa kecil, inner child, rindu…)", d.nostalgia)]
R = pd.DataFrame(rows).set_index("group"); R["return_ratio"] = R.org_follow_share / R.post_share
print(R.round(2).to_string())
print("\nnostalgia posts:"); print(d.loc[d.nostalgia, ["date", "type", "topic", "reach", "follows", "boosted"]].assign(cap=t[d.nostalgia].str[:70]).to_string())
print()
sw = d.topic.eq("Self-worth & emotions"); named = t.str.contains(r"cemas|takut|capek|lelah|bingung|overthinking|insecure|cerita|sedih|marah|kecewa")
for nm, m in [("SW in NMF0 ruang aman", sw & d.nmf.eq(0)), ("SW not NMF0", sw & ~d.nmf.eq(0)), ("SW named feeling", sw & named), ("SW no named feeling", sw & ~named),
              ("NMF0 all", d.nmf.eq(0)), ("NMF0 named", d.nmf.eq(0) & named), ("NMF0 not named", d.nmf.eq(0) & ~named),
              ("burnout+parent+nostalgia", d.topic.isin(["Work stress & burnout", "Parenting & child"]) | d.nostalgia)]:
    print(row(nm, m))
# 2026 only post share, and 2026 H2
for per, m0 in [("2026", d.date.dt.year.eq(2026)), ("H2 2026", d.date >= "2026-07-01")]:
    print(per, (d[m0].topic.value_counts(normalize=True).round(3)).to_dict())
# median per post follows/1k for robustness
o2 = d[o & (d.reach >= 200)].assign(r=lambda x: 1000 * x.follows / x.reach)
print(o2.groupby("topic").r.agg(["count", "median", "mean"]).round(2))
print("nostalgia med", o2[o2.nostalgia].r.median(), "base", 1000*base)
print("\n=== PORTFOLIO")
weak = (d.nmf.eq(0) & ~named) | d.topic.isin(["Love & relationships", "Events & media", "Psychologist & service intro", "Seasonal & greetings", "B2B & institutions", "Other / untagged"])
grow = d.topic.isin(["Work stress & burnout", "Parenting & child"]) | d.nostalgia
for nm, m in [("weak union", weak), ("grow union", grow), ("career", d.topic.eq("Career & study direction")), ("named feeling all topics", named & ~weak),
              ("ruang aman not named", d.nmf.eq(0) & ~named), ("psych", d.topic.eq("Psychologist & service intro")), ("other+seas+b2b", d.topic.isin(["Seasonal & greetings", "B2B & institutions", "Other / untagged"]))]:
    r = row(nm, m); print({k: (round(v, 3) if isinstance(v, float) else v) for k, v in r.items()})
for per, m0 in [("2026", d.date.dt.year.eq(2026)), ("H2 2026", d.date >= "2026-07-01")]:
    print(per, "weak", round(weak[m0].mean(), 3), "grow", round(grow[m0].mean(), 3))
x = d[weak & ~d.nmf.eq(0)]; print("weak w/o nmf0 overlap ok;", (d.nmf.eq(0) & ~named & grow).sum(), "overlap ruang-aman with grow")
print(d.loc[d.nmf.eq(0) & ~named & o, ["date","type","reach","follows"]].assign(cap=t.str[:60]).sort_values("reach", ascending=False).head(6).to_string())
print("\n=== FINAL (weak excludes grow and named)")
weak2 = weak & ~grow & ~named; keep_named = named & ~grow & ~(d.nmf.eq(0) & ~named)
y26 = d.date.dt.year.eq(2026)
for nm, m in [("KURANGI union", weak2), ("PERBESAR union", grow), ("ruang aman not named, ex grow", d.nmf.eq(0) & ~named & ~grow),
              ("love", d.topic.eq("Love & relationships")), ("events", d.topic.eq("Events & media")), ("named feeling (any)", named)]:
    r = row(nm, m); r["share26"] = m[y26].mean(); r["shareH2"] = m[d.date >= "2026-07-01"].mean()
    print({k: (round(float(v), 3) if isinstance(v, (float, np.floating)) else v) for k, v in r.items()})
print("\n=== SHARE26", y26.sum())
for nm, m in [("burnout", d.topic.eq("Work stress & burnout")), ("parent", d.topic.eq("Parenting & child")), ("nostalgia", d.nostalgia),
              ("career", d.topic.eq("Career & study direction")), ("psych", d.topic.eq("Psychologist & service intro")),
              ("other", d.topic.isin(["Seasonal & greetings", "B2B & institutions", "Other / untagged"])), ("named", named)]:
    print(nm, int(m[y26].sum()), round(m[y26].mean(), 3))
