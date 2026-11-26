"""Engagement read of @temanjourney_id posts: which content earns likes, saves, comments and above all shares,
and whether that content also earns follows and chats (the 'trifecta').

Rates are per 1,000 reach on organic posts (boosted posts excluded so paid reach does not dilute them).
Three layers, from simple to model-based:
1. scorecards: rate per group, with the group's best post removed as a robustness check;
2. NB GLM per outcome (count ~ format + topic + caption job + opening + half-year, offset log reach): rate ratios;
3. ML: gradient boosted trees (Poisson loss on the per-reach rate, weighted by reach), repeated 5-fold CV against the
   account-average baseline, and permutation importance per feature. n is small (about 210 posts), so the CV score
   says how much of the post-to-post spread the features can predict at all.
Run: python -I engagement.py
"""
import re
import numpy as np, pandas as pd
import content as c

OUT = ["likes", "saves", "shares", "comments", "follows"]
FEATS = ["type", "topic", "job", "opening", "half"]
SMALL_TOPICS = {"Seasonal & greetings", "B2B & institutions", "Other / untagged"}   # < 15 posts, folded together


def data():
    d = c.posts(); d["opening"] = d.caption.map(c.opening)
    d["half"] = d.published.dt.year.astype(str) + "H" + np.where(d.published.dt.month > 6, "2", "1")
    d["topic_m"] = d.topic.where(~d.topic.isin(SMALL_TOPICS), "Lainnya")
    return d


def organic(d):
    return d[(~d.boosted) & (d.reach > 0)].copy()


def scorecard(o, by):
    """Per group: organic rates per 1k reach, and the share and save rate with the group's single best post removed."""
    def f(g):
        R = g.reach.sum(); r = {k: 1000 * g[k].sum() / R for k in OUT}
        for k in ("shares", "saves"):
            i = g[k].idxmax(); r[f"{k}_wo_top"] = 1000 * g.drop(i)[k].sum() / max(g.drop(i).reach.sum(), 1)
        r["eng"] = 1000 * g[["likes", "saves", "shares", "comments"]].sum().sum() / R
        return pd.Series({"posts": len(g), "reach": R, **r})
    return o.groupby(by).apply(f)


def glm(o, y):
    import statsmodels.formula.api as smf, statsmodels.api as sm
    x = o.copy(); x["off"] = np.log(x.reach)
    m = smf.glm(f"{y} ~ C(type, Treatment('Carousel')) + C(topic_m, Treatment('Self-worth & emotions')) + "
                "C(job, Treatment('Reflect / feel')) + C(opening, Treatment('Pernyataan')) + C(half, Treatment('2026H1'))",
                data=x, offset=x.off, family=sm.families.NegativeBinomial(alpha=1.0)).fit()
    ci = m.conf_int()
    t = pd.DataFrame({"rr": np.exp(m.params), "lo": np.exp(ci[0]), "hi": np.exp(ci[1]), "p": m.pvalues})
    t.index = [re.sub(r"C\((\w+).*?\)\[T\.(.*)\]", r"\1: \2", i) for i in t.index]
    return t.drop("Intercept")


def ml(o, y, reps=10, seed=0):
    """Repeated 5-fold CV of a Poisson GBM on the per-reach rate, vs predicting the training-set average rate.
    Returns the share of Poisson deviance explained out of fold (D2) and permutation importance (drop in D2)."""
    from sklearn.ensemble import HistGradientBoostingRegressor
    from sklearn.model_selection import KFold
    from sklearn.metrics import mean_poisson_deviance
    X = pd.get_dummies(o[FEATS].astype(str), dtype=float); groups = {f: [k for k in X.columns if k.startswith(f + "_")] for f in FEATS}
    r = (o[y] / o.reach).values; w = o.reach.values
    rng = np.random.default_rng(seed); d2, imp = [], {f: [] for f in FEATS}
    def dev(t, p, ww): return mean_poisson_deviance(t, np.clip(p, 1e-9, None), sample_weight=ww)
    for rep in range(reps):
        for tr, te in KFold(5, shuffle=True, random_state=seed + rep).split(X):
            m = HistGradientBoostingRegressor(loss="poisson", max_depth=3, learning_rate=0.05, max_iter=150,
                                              min_samples_leaf=10, l2_regularization=1.0, random_state=rep)
            m.fit(X.iloc[tr], r[tr], sample_weight=w[tr])
            base = np.full(len(te), np.average(r[tr], weights=w[tr]))
            d0 = dev(r[te], base, w[te]); dm = dev(r[te], m.predict(X.iloc[te]), w[te]); d2.append(1 - dm / d0)
            for f, cols in groups.items():
                Xp = X.iloc[te].copy(); Xp[cols] = Xp[cols].values[rng.permutation(len(te))]
                imp[f].append((dev(r[te], m.predict(Xp), w[te]) - dm) / d0)
    return float(np.mean(d2)), pd.Series({f: np.mean(v) for f, v in imp.items()}).sort_values(ascending=False)


def trifecta(d, by):
    """Per group: organic share, save and follow rates vs the account, plus the IG chat lift (2026 posts)."""
    o = organic(d); base = {k: 1000 * o[k].sum() / o.reach.sum() for k in ("shares", "saves", "follows")}
    s = scorecard(o, by)
    t = pd.DataFrame({"posts": s.posts, "share_idx": s.shares / base["shares"], "save_idx": s.saves / base["saves"],
                      "follow_idx": s.follows / base["follows"], "share_wo_top_idx": s.shares_wo_top / base["shares"]})
    g = c.group_drivers(d, {k: (d[by] == k).values for k in d[by].dropna().unique()})
    t = t.join(g[["chat_lift", "p_chat"]])
    t["legs"] = (t[["share_idx", "follow_idx", "chat_lift"]] >= 1).sum(axis=1)
    return t, base


if __name__ == "__main__":
    pd.set_option("display.width", 250); pd.set_option("display.max_columns", 30)
    from scipy.stats import spearmanr
    d = data(); o = organic(d)
    print("organic posts", len(o), {k: round(1000 * o[k].sum() / o.reach.sum(), 2) for k in OUT})
    x = o[o.reach >= 200]
    print("\n== Post-level Spearman with follow rate (organic, reach >= 200, n=%d)" % len(x))
    for k in ["likes", "saves", "shares", "comments"]:
        r = spearmanr(x[k] / x.reach, x.follows / x.reach); print(f"  {k:9s} rho={r.statistic:+.2f} p={r.pvalue:.3f}")
    for by in ["type", "topic_m", "job", "opening", "half"]:
        print(f"\n== Scorecard by {by}"); print(scorecard(o, by).round(2).sort_values("shares", ascending=False).to_string())
    for y in ["shares", "saves", "likes", "comments"]:
        t = glm(o, y); print(f"\n== NB GLM {y} (rate ratio vs carousel / self-worth / reflect / statement / 2026H1)")
        print(t[t.p < 0.2].round(3).sort_values("rr").to_string())
    for y in ["shares", "saves", "likes", "comments", "follows"]:
        s, imp = ml(o, y); print(f"\n== GBM {y}: out-of-fold deviance explained D2 = {s:.3f}"); print(imp.round(3).to_string())
    for by in ["type", "topic_m", "job", "opening"]:
        t, base = trifecta(d, by); print(f"\n== Trifecta by {by}"); print(t.round(2).sort_values("legs", ascending=False).to_string())
