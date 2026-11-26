"""2027 forecast: followers and leads (chats) under a Rp20M ad budget, with a conversion gate after Q1.
Run: python -I -W ignore forecast_2027.py  ->  ../deck/forecast_2027.json (read by build_forecast_xlsx.py, deck, docx)

Why a hierarchical statistical model and not a machine-learning forecast
- We have 11 months of 2026 data and only 4 months (Aug-Nov) where chats were recorded properly. A time-series
  or ML forecaster would learn from about 11 points and would overfit. In the deck (slide 41) a gradient boosting
  model could not predict follows from topic or format better than chance, so a black-box forecast would add noise.
- The 2027 plan changes the inputs (more reels, a new budget, a fixed funnel). Those values are outside the 2026
  range, so a model that only extrapolates past months cannot answer "what if". A model built from rates can.
- The hierarchy lets small groups borrow strength: a topic with 9 posts (parenting) is pulled toward the overall
  rate, so one lucky post does not set next year's plan.

Structure (each level feeds the next)
1. Budget per month -> chat ads and reel boosts.
2. Posts per month by format -> organic reach per post (resampled from H2 2026 organic posts).
3. Follows per 1,000 reach: negative binomial with format and semester fixed effects and a topic random effect
   (empirical Bayes shrinkage of the topic log rate ratios, DerSimonian-Laird tau^2).
4. Kept followers = post follows x a factor calibrated on Jul-Oct 2026 (profile/search follows minus unfollows).
5. Chats = non-ad chats (Poisson) + chat-ad spend / cost per chat.
6. Chat -> form (by source: ad vs non-ad) -> paid client, each a beta posterior from Aug-Nov 2026 counts.
   Scenario A: Q1 funnel fix reaches the 2.5x target by March, budget rises in S2.
   Scenario B: the fix does not happen, conversion stays at 2026 and the ad budget stays at the 2026 rate.
7. Monte Carlo, 5,000 runs: P10 / P50 / P90 per month."""
import sys, json, pathlib; sys.path.insert(0, str(pathlib.Path(__file__).parent))
import numpy as np, pandas as pd, warnings; warnings.filterwarnings("ignore")
import statsmodels.formula.api as smf, statsmodels.api as sm
import content as CT
from ads import spend
from funnel import leads
from organic import join_months
import counseling

OUT = pathlib.Path(__file__).resolve().parents[1] / "deck" / "forecast_2027.json"
RNG = np.random.default_rng(2027); N = 5000
MONTHS = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"]

# ------------------------------------------------------------------ plan (the levers; mirrored in the Excel Inputs sheet)
POSTS = 20                                  # feed posts per month (Sep-Oct 2026: 21-22)
FMT_PLAN = {  # posts per month by format: reels ramp while the team learns the 48-hour check
    "Reel":     [8, 9, 10, 11, 11, 11, 12, 12, 12, 12, 12, 12],
    "Carousel": [10, 9, 8, 8, 8, 8, 7, 7, 7, 7, 7, 7],
    "Gambar":   [2, 2, 2, 1, 1, 1, 1, 1, 1, 1, 1, 1],
}
BUDGET = {  # Rp per month. A = gate met at end of Q1; B = gate not met (2026 rate kept all year)
    "A": [1.0e6] * 3 + [2.0e6 / 3] * 3 + [2.5e6] * 6,
    "B": [1.0e6] * 3 + [2.0e6 / 3] * 3 + [1.0e6] * 6,
}
CHAT_SHARE = [0.7] * 3 + [0.5] * 3 + [0.6] * 6   # share of the month's ad budget for chat ads (rest = reel boosts)
TOPIC_ROLE = {  # fixed-role topics: share of feed set by their job, not by follow rate
    "B2B & institutions": 0.05, "Psychologist & service intro": 0.10, "Events & media": 0.03, "Hiring & volunteer": 0.02,
}
TOPIC_BOUNDS = {  # follow-driven topics: (min, max) share of feed
    "Work stress & burnout": (0.10, 0.25), "Career & study direction": (0.20, 0.30), "Self-worth & emotions": (0.10, 0.25),
    "Parenting & child": (0.05, 0.15), "Love & relationships": (0.03, 0.05),
}
FIX_TARGET = 2.5  # lead -> paid client multiple at the end of Q1 (scenario A), at the Aug-Nov 2026 source mix
# How the 2.5x is reached. The leak is mostly in ad chats (4.9% fill the form vs 27% of other chats; 125 of 194 DM
# askers went quiet after the link), so most of the uplift sits there:
FIX = {"form_ad": 4.0,      # ad chat -> form: 4.9% -> about 20% (reply script, follow-up within 24 h, form link in WA)
       "form_nonad": 1.45,  # other chats -> form: 27% -> about 39%
       "paid": 1.5}         # form -> paid: 43% -> about 65% (payment reminder, slot offered in the same chat)
RAMP = [0.3, 0.7, 1.0] + [1.0] * 9  # share of the fix in place in Jan, Feb, Mar, then held
PRICE, SESSIONS_PER_CLIENT, ROAS_MIN = 500_000, 1.13, 1.7
START_FOLLOWERS = 3838 + 290  # 24 Nov 2026 count + about one month of H2 2026 net follows for December


def follow_model():
    d = CT.posts(); d = d[(d.published >= "2026-01-01") & (d.reach > 0)].copy()
    d["sem"] = np.where(d.published >= "2026-07-01", "H2", "H1")
    d["topic"] = d.topic.where(~d.topic.isin(["Seasonal & greetings", "Other / untagged"]), "Other")
    d["lr"] = np.log(d.reach / 1000)
    f = "follows ~ C(type, Treatment('Carousel')) + C(sem) + boosted + C(topic, Treatment('Self-worth & emotions'))"
    alpha = smf.negativebinomial(f, d, offset=d.lr).fit(disp=0).params["alpha"]
    m = smf.glm(f, data=d, offset=d.lr, family=sm.families.NegativeBinomial(alpha=alpha)).fit()
    # topic random effect: shrink the fixed-effect log rate ratios toward 0 (the base topic) by their precision
    tk = [k for k in m.params.index if k.startswith("C(topic")]
    b, se = m.params[tk].values, m.bse[tk].values
    w = 1 / se**2; Q = np.sum(w * (b - np.sum(w * b) / w.sum())**2)
    tau2 = max(0.0, (Q - (len(b) - 1)) / (w.sum() - np.sum(w**2) / w.sum()))
    B = tau2 / (tau2 + se**2)                      # weight on the topic's own data
    post_mu, post_sd = B * b, np.sqrt(B) * se
    names = [k.split("[T.")[1][:-1] for k in tk]
    topics = pd.DataFrame({"raw_rr": np.exp(b), "posts": [int((d.topic == n).sum()) for n in names],
                           "shrink_weight": B, "rr": np.exp(post_mu), "rr_lo": np.exp(post_mu - 1.2816 * post_sd),
                           "rr_hi": np.exp(post_mu + 1.2816 * post_sd), "mu": post_mu, "sd": post_sd}, index=names)
    topics.loc["Self-worth & emotions"] = [1, int((d.topic == "Self-worth & emotions").sum()), 1, 1, 1, 1, 0, 0]
    # format rates per 1,000 reach in H2, organic, base topic; draw with the GLM covariance
    fk = ["Intercept", "C(type, Treatment('Carousel'))[T.Gambar]", "C(type, Treatment('Carousel'))[T.Reel]", "C(sem)[T.H2]"]
    mu, cov = m.params[fk].values, m.cov_params().loc[fk, fk].values
    draws = RNG.multivariate_normal(mu, cov, N)
    base = draws[:, 0] + draws[:, 3]
    fmt = {"Carousel": np.exp(base), "Gambar": np.exp(base + draws[:, 1]), "Reel": np.exp(base + draws[:, 2])}
    return d, m, alpha, tau2, topics, fmt


def topic_mix(topics):
    """Balanced mix: fixed-role topics take their share; the rest is split in proportion to the shrunk follow rate
    (the hierarchy already pulls small topics toward the average), clipped to the bounds, then renormalised."""
    free = 1 - sum(TOPIC_ROLE.values())
    score = {t: topics.loc[t, "rr"] for t in TOPIC_BOUNDS}
    share = {t: free * s / sum(score.values()) for t, s in score.items()}
    for _ in range(50):  # clip and redistribute
        fixed = {t: min(max(v, TOPIC_BOUNDS[t][0]), TOPIC_BOUNDS[t][1]) for t, v in share.items()}
        loose = [t for t in share if TOPIC_BOUNDS[t][0] < fixed[t] < TOPIC_BOUNDS[t][1]]
        gap = free - sum(fixed.values())
        if abs(gap) < 1e-9 or not loose: share = fixed; break
        tot = sum(score[t] for t in loose)
        share = {t: fixed[t] + (gap * score[t] / tot if t in loose else 0) for t in fixed}
    mix = {**{t: round(v, 3) for t, v in share.items()}, **TOPIC_ROLE}
    return mix


def funnel_counts():
    L = leads(); L = L[(L.date >= "2026-08-01") & (L.date < "2026-12-01")]
    ad = L.campaign.notna() & ~L.campaign.fillna("").str.contains("Organik")
    b = counseling.b2c(); b = b[b.month.isin([8, 9, 10, 11])]
    months = 116 / 30.4  # 1 Aug to 25 Nov
    return {"chats_ad": int(ad.sum()), "forms_ad": int((ad & L.form.eq("Ya")).sum()),
            "chats_nonad": int((~ad).sum()), "forms_nonad": int((~ad & L.form.eq("Ya")).sum()),
            "registered": int(len(b)), "paid": int(b.paid.sum()), "months": months,
            "nonad_per_month": (~ad).sum() / months}


def kept_factor(d):
    j = join_months().set_index("join_month").current_followers_who_joined
    kept = j.loc["2026-07":"2026-10"].sum()
    pf = d[(d.published >= "2026-07-01") & (d.published < "2026-11-01")].follows.sum()
    return kept / pf, int(kept), int(pf)


def h2_reach(d):
    o = d[(d.published >= "2026-07-01") & ~d.boosted]
    return {f: o[o.type == f].reach.values for f in ["Reel", "Carousel", "Gambar"]}


def simulate(scn, fmt, topics, mix, reach, fc, kept):
    tmult = np.zeros(N)  # mix-weighted topic multiplier per draw
    for t, s in mix.items():
        if t in topics.index: tmult += s * np.exp(RNG.normal(topics.loc[t, "mu"], topics.loc[t, "sd"], N))
        else: tmult += s * 1.0
    # boosts: Rp per follow on reels that already pass 6/1k organically (stop rule Rp5,000); lognormal, 80% 3.5k-10k
    cpf = np.exp(RNG.normal(np.log(6000), 0.42, N))
    cpc = np.exp(RNG.normal(np.log(30000), 0.20, N))   # Rp per chat (deck: Rp24-34k in 2026, DM + WA)
    p_form_ad = RNG.beta(fc["forms_ad"] + 1, fc["chats_ad"] - fc["forms_ad"] + 1, N)
    p_form_non = RNG.beta(fc["forms_nonad"] + 1, fc["chats_nonad"] - fc["forms_nonad"] + 1, N)
    p_paid = RNG.beta(fc["paid"] + 1, fc["registered"] - fc["paid"] + 1, N)
    eff = RNG.uniform(0.75, 1.15, N)  # how fully the fix lands (A only): 75% to 115% of the planned uplift
    out = {k: np.zeros((N, 12)) for k in ["follows", "kept", "chats", "chats_ad", "forms", "clients", "clients_ad", "spend", "rate_mix", "kept_boost"]}
    W_AD = fc["chats_ad"] / (fc["chats_ad"] + fc["chats_nonad"])
    base = W_AD * p_form_ad * p_paid + (1 - W_AD) * p_form_non * p_paid   # 2026 baseline per draw
    for mi in range(12):
        budget = BUDGET[scn][mi]; chat_rp = budget * CHAT_SHARE[mi]; boost_rp = budget - chat_rp
        foll = np.zeros(N)
        for f, plan in FMT_PLAN.items():
            n = plan[mi]
            r = RNG.choice(reach[f], (N, n)).sum(1) / 1000
            lam = r * fmt[f] * tmult
            # sum of n negative binomial posts ~ Poisson-gamma with shape n/alpha (post-level overdispersion kept)
            foll += RNG.poisson(lam * RNG.gamma(n / fc["alpha"], fc["alpha"] / n, N))
        boost = RNG.poisson(boost_rp / cpf)   # boosted follows: no profile/search bonus, so no kept factor
        ch_ad = RNG.poisson(chat_rp / cpc); ch_non = RNG.poisson(fc["nonad_per_month"], N)
        up_a = up_n = up_p = 1.0
        if scn == "A":
            k = RAMP[mi] * eff
            up_a, up_n, up_p = (1 + (FIX[x] - 1) * k for x in ("form_ad", "form_nonad", "paid"))
        fa, fn, pp = np.clip(p_form_ad * up_a, 0, 1), np.clip(p_form_non * up_n, 0, 1), np.clip(p_paid * up_p, 0, 1)
        forms_ad = RNG.binomial(ch_ad, fa); forms_non = RNG.binomial(ch_non, fn)
        out["rate_mix"][:, mi] = (W_AD * fa + (1 - W_AD) * fn) * pp   # lead -> paid at the fixed 2026 source mix
        cl_ad = RNG.binomial(forms_ad, pp); cl_non = RNG.binomial(forms_non, pp)
        out["follows"][:, mi] = foll + boost; out["kept"][:, mi] = foll * kept + boost; out["kept_boost"][:, mi] = boost
        out["chats"][:, mi] = ch_ad + ch_non; out["chats_ad"][:, mi] = ch_ad
        out["forms"][:, mi] = forms_ad + forms_non
        out["clients"][:, mi] = cl_ad + cl_non; out["clients_ad"][:, mi] = cl_ad
        out["spend"][:, mi] = budget
    out["cum_followers"] = START_FOLLOWERS + np.cumsum(out["kept"], 1)
    out["lead_to_paid"] = out["clients"].sum(1, keepdims=True) / np.maximum(out["chats"].sum(1, keepdims=True), 1)
    q = lambda a: {p: np.percentile(a, v, axis=0).round(1).tolist() for p, v in [("p10", 10), ("p50", 50), ("p90", 90)]}
    res = {k: q(v) for k, v in out.items() if k not in ("lead_to_paid", "rate_mix", "kept_boost")}
    res["rate_mix"] = {p: np.percentile(out["rate_mix"], v, axis=0).round(3).tolist() for p, v in [("p10", 10), ("p50", 50), ("p90", 90)]}
    mult_mar = out["rate_mix"][:, 2] / base
    # gate ROAS: February and March together (January is the set-up month of the fix)
    roas_q1 = out["clients_ad"][:, 1:3].sum(1) * PRICE * SESSIONS_PER_CLIENT / np.maximum((out["spend"][:, 1:3] * np.array(CHAT_SHARE)[1:3]).sum(1), 1)
    res["gate"] = {"mult_march": np.percentile(mult_mar, [10, 50, 90]).round(2).tolist(),
                   "p_mult_ok": round(float((mult_mar >= FIX_TARGET).mean()), 2),
                   "roas_q1": np.percentile(roas_q1, [10, 50, 90]).round(2).tolist(),
                   "p_roas_ok": round(float((roas_q1 >= ROAS_MIN).mean()), 2),
                   "p_both": round(float(((mult_mar >= FIX_TARGET) & (roas_q1 >= ROAS_MIN)).mean()), 2),
                   "p_mult_2x_and_roas": round(float(((mult_mar >= 2.0) & (roas_q1 >= ROAS_MIN)).mean()), 2)}
    tot = lambda k, sl=slice(None): np.percentile(out[k][:, sl].sum(1), [10, 50, 90]).round(0).tolist()
    res["year"] = {k: tot(k) for k in ["kept", "kept_boost", "chats", "forms", "clients", "clients_ad", "spend"]}
    res["year"]["end_followers"] = np.percentile(out["cum_followers"][:, -1], [10, 50, 90]).round(0).tolist()
    for nm, sl in [("q1", slice(0, 3)), ("q2", slice(3, 6)), ("s2", slice(6, 12))]:
        res[nm] = {k: tot(k, sl) for k in ["kept", "chats", "forms", "clients", "clients_ad", "spend"]}
        r = out["clients"][:, sl].sum(1) / np.maximum(out["chats"][:, sl].sum(1), 1)
        res[nm]["lead_to_paid"] = np.percentile(r, [10, 50, 90]).round(3).tolist()
        roas = out["clients_ad"][:, sl].sum(1) * PRICE * SESSIONS_PER_CLIENT / np.maximum((out["spend"][:, sl] * np.array(CHAT_SHARE)[sl]).sum(1), 1)
        res[nm]["roas_chat"] = np.percentile(roas, [10, 50, 90]).round(2).tolist()
        res[nm]["p_roas_ok"] = round(float((roas >= ROAS_MIN).mean()), 2)
    return res


if __name__ == "__main__":
    d, m, alpha, tau2, topics, fmt = follow_model()
    fc = funnel_counts(); fc["alpha"] = alpha
    kept, kj, kpf = kept_factor(d)
    reach = h2_reach(d)
    mix = topic_mix(topics)
    base_rate = fc["paid"] / (fc["chats_ad"] + fc["chats_nonad"])
    print(f"alpha {alpha:.2f}  tau2 {tau2:.3f}  kept factor {kept:.2f} ({kj}/{kpf})")
    print(topics.round(2).to_string())
    print({f: round(float(np.median(v)), 2) for f, v in fmt.items()}, "follows per 1k, H2 organic, base topic")
    print({f: (len(v), int(np.median(v))) for f, v in reach.items()})
    print("funnel", fc, f"baseline lead->paid {base_rate:.3f}, target {base_rate*FIX_TARGET:.3f}")
    print("mix", mix, round(sum(mix.values()), 3))
    # backtest: Jul-Oct 2026 monthly inputs (actual post counts by format, spend Rp0.80M/month, 40% of it boosts)
    h2 = d[(d.published >= "2026-07-01") & (d.published < "2026-11-01")]
    cnt = h2.type.value_counts() / 4
    tm = sum(s * np.exp(topics.loc[t, "mu"]) if t in topics.index else s for t, s in
             (h2.topic.value_counts(normalize=True)).items())
    org = sum(cnt.get(f, 0) * np.mean(reach[f]) / 1000 * np.median(fmt[f]) for f in reach) * tm
    bt = {"model_kept_per_month": round(org * kept + 0.8e6 * 0.4 / 6000), "actual_kept_per_month": round(kj / 4),
          "posts_per_month": cnt.round(1).to_dict()}
    print("backtest", bt)
    res = {s: simulate(s, fmt, topics, mix, reach, fc, kept) for s in ["A", "B"]}
    for s in "AB": print(s, {k: res[s]["year"][k] for k in res[s]["year"]}); print("  q1", res[s]["q1"]); print("  s2", res[s]["s2"])
    fmt_rate = {f: [round(float(np.percentile(v, p)), 2) for p in (10, 50, 90)] for f, v in fmt.items()}
    j = {"months": MONTHS, "plan": {"posts": POSTS, "formats": FMT_PLAN, "budget": BUDGET, "chat_share": CHAT_SHARE,
         "fix_target": FIX_TARGET, "fix": FIX, "ramp": RAMP, "price": PRICE, "sessions_per_client": SESSIONS_PER_CLIENT,
         "roas_min": ROAS_MIN, "start_followers": START_FOLLOWERS, "cpf_median": 6000, "cpc_median": 30000},
         "inputs": {"alpha": round(alpha, 3), "tau2": round(tau2, 4), "kept_factor": round(kept, 3), "kept_join": kj, "kept_post_follows": kpf,
                    "format_rate_per_1k": fmt_rate, "reach_median": {f: int(np.median(v)) for f, v in reach.items()}, "reach_mean": {f: float(np.mean(v)) for f, v in reach.items()},
                    "reach_n": {f: len(v) for f, v in reach.items()}, "funnel": {k: (round(v, 3) if isinstance(v, float) else v) for k, v in fc.items()},
                    "baseline_lead_to_paid": round(base_rate, 4), "target_lead_to_paid": round(base_rate * FIX_TARGET, 4)},
         "backtest": bt, "topics": topics.round(3).reset_index(names="topic").to_dict("records"), "topic_mix": mix, "result": res}
    OUT.write_text(json.dumps(j, indent=1)); print("saved", OUT)
