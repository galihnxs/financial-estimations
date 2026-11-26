"""Psychologist on the feed: introduction posts vs posts where a psychologist talks about a topic.

A post is a psychologist post when its caption names a TJ or advisor psychologist (content.PEOPLE) or carries a
psychologist marker (M.Psi, 'psikolog kami', 'teman psikolog'). Introduction = caption opens as an introduction (halo, meet, mari berkenalan, [teman psikolog]). Promo & event =
event, webinar, Career Reading, thanks or booking captions. Everything else is 'membahas topik'.
Follow: organic follows per 1k organic reach vs the account. Chat: ad-adjusted IG chat rate ratio (chat_model).
Run: python -I psych_posts.py
"""
import re, numpy as np, pandas as pd
import content as c, chat_model as cm

PSY = "|".join(p for _, r, p in c.PEOPLE if r.startswith("Psikolog")) + r"|m\.psi|psikolog kami|teman psikolog|psikolog (klinis|pendidikan|industri)"
INTRO = r"^\W*(\[teman psikolog|halo|meet)|mari berkenalan|kenalan dengan|perkenalan|introducing|hijacked"
PROMO = r"career reading|webinar|this weekend|summit|terima kasih|metro ?tv|halloween|wellness check|1-on-1|daftar|registrasi|link di bio|bit\.ly|pengumuman beasiswa|model kompetensi guru|pendidikan yang kuat"


def frame():
    d = c.posts().reset_index(drop=True); t = d.caption.fillna("").map(c._text)
    d["psy"] = t.str.contains(PSY)
    intro = t.str[:250].str.contains(INTRO); promo = ~intro & (t.str.contains(PROMO) | d.topic.isin(["Events & media", "B2B & institutions"]))
    d["psy_kind"] = np.where(~d.psy, "", np.where(intro, "kenalan", np.where(promo, "promo & event", "membahas topik")))
    return d, t


def summary():
    d, t = frame(); o = (~d.boosted) & (d.reach > 0); base = d.follows[o].sum() / d.reach[o].sum()
    df = cm.daily_frame(); in26 = (d.date >= cm.DAYS[0]) & (d.date <= cm.DAYS[-1]); df["anypost"] = cm.window(d.date[in26])
    rows = []
    for k, m in [("semua post psikolog", d.psy), ("kenalan", d.psy_kind.eq("kenalan")), ("promo & event", d.psy_kind.eq("promo & event")),
                  ("membahas topik", d.psy_kind.eq("membahas topik")), ("membahas topik: reel", d.psy_kind.eq("membahas topik") & d.type.eq("Reel")),
                  ("membahas topik: carousel", d.psy_kind.eq("membahas topik") & d.type.eq("Carousel"))]:
        mo = m & o; m26 = m & in26
        r = {"group": k, "posts": int(m.sum()), "organic": int(mo.sum()), "follows": int(d.follows[mo].sum()),
             "follow_per_1k": 1000 * d.follows[mo].sum() / d.reach[mo].sum(), "follow_idx": d.follows[mo].sum() / d.reach[mo].sum() / base,
             "median_per_1k": float((1000 * d.follows[mo] / d.reach[mo]).median()), "posts26": int(m26.sum())}
        if m26.sum() >= 5:
            df["g"] = cm.window(d.date[m26]); rr, p, ad, ci = cm.fit(df, "g"); r.update(chat_rr=rr, p_chat=p)
        rows.append(r)
    return pd.DataFrame(rows).set_index("group"), d, t, base


if __name__ == "__main__":
    pd.set_option("display.width", 250)
    s, d, t, base = summary(); print("account follow per 1k", round(1000 * base, 2)); print(s.round(2).to_string())
    x = d[d.psy].assign(cap=t[d.psy].str[:75].str.replace("\n", " "), r=lambda z: (1000 * z.follows / z.reach).round(1))
    print(x[["date", "type", "psy_kind", "topic", "boosted", "reach", "follows", "r", "cap"]].sort_values(["psy_kind", "r"], ascending=False).to_string())
