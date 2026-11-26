"""Content analysis for Jul 2025 - Nov 2026: cost per follower (organic vs boosted), which content wins
followers vs chats, and a simple topic clustering of captions. Run: python -I -W ignore content.py

Method
- Topics: an unsupervised TF-IDF + NMF model on captions was run first (topic_model()) to find candidate topics.
  Its groups were noisy (mixed Indonesian/English, short captions), so its top terms were turned into a
  keyword tagger (TOPICS). Each post gets the topic with the most keyword hits (ties: list order).
- Post job (what the post asks the reader to do) is tagged separately (JOBS).
- Follows per post come from the post export. Boosted = reach >= 5,000 (proxy; the export has no paid flag).
- Chats: leads have no post ID. Two signals are used: (1) the campaign label on 65 leads, (2) IG leads in the
  3 days from a post (day 0-2) vs the expected count at that month's daily rate. Signal (2) is directional only."""
import sys, re, pathlib; sys.path.insert(0, str(pathlib.Path(__file__).parent))
import numpy as np, pandas as pd
from load import load
from ads import spend
from funnel import leads
from organic import join_months, BOOST, RAW
pd.set_option("display.width", 250)

TOPICS = [  # (topic, keywords) - regex fragments, matched on the lower-cased caption without references
  ("Career & study direction", r"career|karier|karir|jurusan|minat bakat|bakat|resign|freelance|kuliah|lpdp|beasiswa|ikigai|kerja beda|pekerjaan|kerjaan|profesi|switch"),
  ("Work stress & burnout", r"burnout|burn out|kantor|senin|lembur|boundar|rekan kerja|atasan|produktif|hustle|overwork|capek|lelah|energi"),
  ("Love & relationships", r"love|cinta|hubungan|pasangan|relationship|pacar|menikah|broken|patah hati|seseorang"),
  ("Self-worth & emotions", r"overthinking|cemas|anxiety|insecure|membandingkan|tertinggal|sendirian|kesepian|inner ?child|healing|self|usia 20|usia 30|20-30|quarter|lifecrisis|luka|perasaan|emosi|bahagia|mindful|introvert|bertahan|dewasa|perjalanan|celebrate|little win|effort|percaya|dream|mimpi|fear|wabi|goal|persimpangan|relate|happy|hidup|ringan|pertemanan|appreciat|perspekti|berjeda"),
  ("Parenting & child", r"\banak\b|si kecil|ayah|bunda|orang tua|tumbuh kembang|remaja|parenting"),
  ("Psychologist & service intro", r"kenalan|meet|teman psikolog|konseling|sesi|curhat|psikolog (pendidikan|klinis|industri)|kak [a-z]+,? (m\.psi|psikolog)|teman jeda|wellness check|m\.psi|psikolog advisor|kak vania|terapis"),
  ("Events & media", r"halloween|teman cerita|hotel|workshop|webinar|career reading|mamaya|metro ?tv|podcast|seminar|talkshow|sabtu|minggu, \d|blok m|pre ?sale|seat|book launching|free activities|voucher|behind the curtain|balik layar|journey to 2026|our teman"),
  ("B2B & institutions", r"bank indonesia|rupiah|cbp|\beap\b|karyawan|perusahaan|ultra mikro|duta|kemendik|instansi|employee"),
  ("Hiring & volunteer", r"intern|volunteer|lowongan|associate psychologist|send your cv|\bcv\b|open recruitment|hiring"),
  ("Seasonal & greetings", r"lebaran|idul|ramadan|natal|tahun baru|hari kesehatan mental|mental health day|kemerdekaan|hut ri|terima kasih|selamat"),
]
JOBS = [  # first match wins
  ("Recruit", r"intern|volunteer|lowongan|associate psychologist|send your cv|open recruitment"),
  ("Sell / book", r"link di bio|tautan di bio|pesan sesi|booking|daftar|register|regist|harga|special price|promo|diskon|rp ?\d|kuota|whatsapp|hubungi|dm kami|coreitera\.com|bit\.?ly"),
  ("Ask / discuss", r"komentar|comment|share|tag teman|gimana dengan|menurutmu|menurut kalian|cerita yuk|absen|tulis"),
  ("Educate", r"referen|riset|research|data menunjukkan|studi|tanda|tips|cara |langkah|\d\. "),
]
def _text(c):
    c = str(c).lower()
    return re.split(r"\breferen(?:si|ce)s?\b|\bsumber\s*:", c)[0]
def topic(c):
    t = _text(c)
    if re.search(JOBS[0][1], t): return "Hiring & volunteer"   # a recruitment post is about hiring, whatever else it says
    hits = [len(re.findall(p, t)) for _, p in TOPICS]
    return TOPICS[int(np.argmax(hits))][0] if max(hits) else "Other / untagged"
def job(c):
    t = _text(c)
    return next((n for n, p in JOBS if re.search(p, t)), "Reflect / feel")

def posts():
    d = load()
    d["topic"] = d.caption.map(topic); d["job"] = d.caption.map(job)
    d["boosted"] = d.reach >= BOOST
    # Better flag for single images: the data download gives Instagram organic reach per post. If total reach is at
    # least 2x organic reach, or the post shows promotion metrics, it was boosted. (Not used for reels: their
    # download reach is Instagram-only, so the gap can be Facebook cross-post reach, not paid.)
    j = pd.read_csv(RAW / "IG_post_insights_from_download_2026-11-24.csv", dtype={"post_id": str})
    j = j[j.type == "Gambar"].set_index("post_id")
    pid = d["ID Postingan"].astype(str)
    has = pid.isin(j.index)
    real = (d.reach / pid.map(j.reach_instagram_organic_or_ig_only).clip(lower=1) >= 2) | pid.map(j.promo).fillna(False).astype(bool)
    d.loc[has, "boosted"] = real[has]
    d["boost_source"] = np.where(has, "download", "reach proxy")
    d["date"] = d.published.dt.normalize()
    return d

def stories():
    """Story insights from the data download (counts only, no usernames)."""
    import json, datetime as dt
    f = RAW / "_confidential" / "IG_data_download_2026-11-24" / "past_instagram_insights" / "stories.json"
    v = lambda m, k: pd.to_numeric(str(m.get(k, {}).get("value", "0")).replace(".", ""), errors="coerce")
    rows = [{"date": pd.Timestamp(dt.datetime.utcfromtimestamp(i["string_map_data"]["Cap Waktu Pembuatan"]["timestamp"])).normalize(),
             **{n: v(i["string_map_data"], k) for n, k in [("reach", "Akun yang dijangkau"), ("replies", "Balasan"), ("follows", "Mengikuti"),
                                                           ("link_taps", "Ketukan tautan eksternal"), ("profile_visits", "Kunjungan profil")]}}
            for i in json.load(open(f))["organic_insights_stories"]]
    return pd.DataFrame(rows)

def cost_per_follower():
    """Quarterly ad spend against follows. Paid view = spend / follows on boosted posts (assumes all spend bought
    those follows: a floor on the true paid cost is not possible because boosted posts also get organic reach)."""
    d = posts(); s = spend(); s = s[~s.topup]
    q = d.groupby("quarter").apply(lambda x: pd.Series({
        "posts": len(x), "boosted_posts": int(x.boosted.sum()),
        "follows_boosted": x.follows[x.boosted].sum(), "follows_organic": x.follows[~x.boosted].sum()}))
    q["spend"] = s.groupby(s.date.dt.to_period("Q")).amount.sum()
    j = join_months(); j["quarter"] = pd.PeriodIndex(j.join_month, freq="M").asfreq("Q")
    q["kept_followers"] = j.groupby("quarter").current_followers_who_joined.sum()
    q = q.fillna(0)
    q["follows_posts"] = q.follows_boosted + q.follows_organic
    q["organic_share"] = q.follows_organic / q.follows_posts
    q["rp_per_boosted_follow"] = q.spend / q.follows_boosted.replace(0, np.nan)
    q["rp_per_post_follow"] = q.spend / q.follows_posts.replace(0, np.nan)
    q["rp_per_kept_follower"] = q.spend / q.kept_followers.replace(0, np.nan)
    q["kept_not_from_posts"] = q.kept_followers - q.follows_posts   # profile, search, Threads, shares (negative = churn)
    return q

def scorecard(d, by):
    o = d[~d.boosted]  # organic posts only for rates, so boost money does not flatter a group
    g = d.groupby(by).agg(posts=("reach", "size"), boosted=("boosted", "sum"), reach_median=("reach", "median"),
                          follows=("follows", "sum"))
    r = o.groupby(by).agg(org_reach=("reach", "sum"), org_follows=("follows", "sum"), org_saves_shares=("saves_shares", "sum"),
                          org_comments=("comments", "sum"), org_any_follow=("follows", lambda x: (x > 0).mean()))
    g = g.join(r)
    g["follows_per_1k_organic"] = 1000 * g.org_follows / g.org_reach
    g["saves_shares_per_1k"] = 1000 * g.org_saves_shares / g.org_reach
    g["comments_per_1k"] = 1000 * g.org_comments / g.org_reach
    return g

def follow_model(d):
    """Negative binomial: follows ~ log reach + format + topic + job + boosted. Returns rate ratios vs the base levels."""
    import statsmodels.formula.api as smf, statsmodels.api as sm
    x = d[d.reach > 0].copy(); x["lr"] = np.log(x.reach)
    m = smf.glm("follows ~ lr + C(type) + C(topic, Treatment('Self-worth & emotions')) + C(job, Treatment('Reflect / feel')) + boosted",
                data=x, family=sm.families.NegativeBinomial(alpha=1.0)).fit()
    ci = m.conf_int()
    out = pd.DataFrame({"rate_ratio": np.exp(m.params), "lo": np.exp(ci[0]), "hi": np.exp(ci[1]), "p": m.pvalues})
    out.index = [re.sub(r"C\((\w+).*?\)\[T\.(.*)\]", r"\1: \2", i) for i in out.index]
    return out.round(3)

CHAT_SOURCE = "combined"   # "combined" = DM prospects + lead tracker (dm_funnel.py); "tracker" = lead tracker only

def ig_chats():
    """Dates of Instagram client chats in 2026. 'combined': every DM thread that asked about a service (first message
    date, from raw/_confidential/dm_threads_2026.csv) plus lead-tracker chats with source Instagram. A tracker chat
    dated 0-3 days after a DM hand-off to WhatsApp is treated as the same person and dropped, one per hand-off."""
    L = leads(); ig = L[L.source.eq("Instagram")].date.dt.normalize().sort_values()
    if CHAT_SOURCE == "tracker": return ig.reset_index(drop=True)
    t = pd.read_csv(RAW / "_confidential/dm_threads_2026.csv", parse_dates=["first_in", "handoff_ts"])
    t = t[t.prospect & t.new_2026]
    left = list(ig)
    for h in t.handoff_ts.dropna().dt.normalize().sort_values():
        k = next((i for i, x in enumerate(left) if h <= x <= h + pd.Timedelta(days=3)), None)
        if k is not None: left.pop(k)
    return pd.Series(sorted(list(t.first_in.dt.normalize()) + left))

def chat_lift(d):
    """IG chats (ig_chats) on post day 0-2 vs expected at that month's daily rate. 2026 only (data start Jan 2026)."""
    ch = ig_chats(); daily = ch.groupby(ch).size()
    days = pd.date_range("2026-01-01", "2026-11-21"); daily = daily.reindex(days, fill_value=0)
    rate = daily.groupby(daily.index.to_period("M")).mean()
    x = d[(d.date >= days[0]) & (d.date <= days[-1])].copy()
    x["obs"] = [daily.loc[t:t + pd.Timedelta(days=2)].sum() for t in x.date]
    x["exp"] = [3 * rate[t.to_period("M")] for t in x.date]
    return x

def lift_pvalue(x, by, n=4000, seed=0):
    """Permutation check: draw the same number of 2026 posts at random and see how often their lift is as far
    from 1 as the group's. Two-sided. Small p = the group's lift is unlikely to be chance timing."""
    rng = np.random.default_rng(seed); obs, exp = x.obs.values, x.exp.values; out = {}
    for k, g in x.groupby(by):
        m = len(g); real = g.obs.sum() / g.exp.sum()
        sims = np.array([obs[i].sum() / exp[i].sum() for i in (rng.choice(len(x), m, replace=False) for _ in range(n))])
        out[k] = np.mean(np.abs(np.log(sims)) >= abs(np.log(real))) if real > 0 else np.nan
    return pd.Series(out, name="p")

def campaign_leads():
    """Leads that carry a campaign label, grouped by the kind of content behind it."""
    L = leads(); c = L[L.campaign.notna()].copy()
    kind = {"Profile Psikolog": "Psychologist face (ad)", "Q&A Psikolog (Psi Vania)": "Psychologist face (ad)",
            "Perkenalan - Psi Nabila": "Psychologist face (ad)", "Tes Penjurusan (Psi Vania)": "Career/study test (ad)",
            "Burn Out (Psi Ferdinan)": "Psychologist face (ad)", "Organik (bukan iklan)": "Organic post",
            "Halloween Special - Hotel TMG": "Event", "Di usia 20-30 - Halloween Special": "Event",
            "World Mental Health Day": "Seasonal", "BTS Podcast Talk Medcom": "Event"}
    c["kind"] = c.campaign.map(kind).fillna("Other")
    return c.groupby(["kind", "campaign"]).agg(leads=("no", "size"), forms=("form", lambda x: (x == "Ya").sum()))

KEYWORD_FAMILIES = {
 "Casual talk (nggak, udah, kadang, gimana)": r"\bnggak\b|\bgak\b|\budah\b|\bkadang\b|\bgimana\b|\bbanget\b|\bsih\b|\baja\b",
 "Burnout & work": r"burnout|burn out|\bkerja\b|kantor|senin|capek|lelah|lembur",
 "Career & study": r"karier|karir|career|jurusan|kuliah|switch|freelance|lpdp",
 "Specific emotions (cemas, overthinking, insecure)": r"cemas|overthinking|anxiety|insecure|\btakut\b|tertinggal|membandingkan",
 "Invite to share (cerita yuk, komen, tulis)": r"cerita yuk|komen|comment|menurutmu|menurut kalian|tulis di|share di",
 "Child & parent": r"\banak\b|ayah|bunda|orang tua|versi kecil|masa kecil",
 "Service words (sesi, konseling, DM, link di bio)": r"\bsesi\b|konseling|\bdm\b|link di bio|tautan di bio|daftar|booking|pesan sesi",
 "Psychologist face (M.Psi, kenalan, kak ...)": r"m\.psi|kenalan|kak [a-z]+|psikolog kami|meet our",
 "Event logistics (WIB, Sabtu, seat)": r"\bwib\b|sabtu|minggu, \d|tempat|\bseat\b|pre ?sale|blok m",
 "Greetings & formal (terima kasih, selamat, Indonesia)": r"terima kasih|selamat|\bindonesia\b|benar-benar|komunitas",
}

def keyword_drivers(d=None, words=None, n=3000, seed=1):
    """Which caption keywords go with more follows and more chats. For each keyword (a word, or a family regex):
    follows per 1k organic reach vs the account rate, and the chat lift of 2026 posts (see chat_lift), each with a
    two-sided permutation p (random post sets of the same size). words=None uses KEYWORD_FAMILIES."""
    d = posts() if d is None else d
    pats = KEYWORD_FAMILIES if words is None else {w: rf"\b{w}\b" for w in words}
    t = d.caption.fillna("").map(_text); o = ((~d.boosted) & (d.reach > 0)).values
    F, R = d.follows.values, d.reach.values; base = F[o].sum() / R[o].sum(); idx = np.where(o)[0]
    x = chat_lift(d); xt = x.caption.fillna("").map(_text); obs, exp = x.obs.values, x.exp.values
    rng = np.random.default_rng(seed); rows = []
    p2 = lambda sims, real: np.mean(np.abs(np.log(sims + 1e-9)) >= abs(np.log(real + 1e-9)))
    for name, p in pats.items():
        m = t.str.contains(p, regex=True).values & o; mc = xt.str.contains(p, regex=True).values
        if m.sum() == 0 or mc.sum() == 0: continue
        rate = F[m].sum() / R[m].sum(); lift = obs[mc].sum() / exp[mc].sum()
        sf = np.array([F[s].sum() / R[s].sum() / base for s in (rng.choice(idx, m.sum(), replace=False) for _ in range(n))])
        sc = np.array([obs[s].sum() / exp[s].sum() for s in (rng.choice(len(x), mc.sum(), replace=False) for _ in range(n))])
        rows.append({"keyword": name, "organic_posts": int(m.sum()), "follows_per_1k": 1000 * rate, "vs_account": rate / base,
                     "p_follow": p2(sf, rate / base), "posts_2026": int(mc.sum()), "chat_lift": lift, "p_chat": p2(sc, lift)})
    return pd.DataFrame(rows).round(3)

def topic_model(k=10):
    """Unsupervised discovery step (TF-IDF + NMF). Returns the top terms per component."""
    from sklearn.feature_extraction.text import TfidfVectorizer
    from sklearn.decomposition import NMF
    stop = """yang dan di ke dari ini itu untuk dengan atau juga kita kamu aku kami mereka dia ada tidak bukan akan sudah belum bisa lebih
    jadi pada dalam karena sebagai saat oleh agar seperti hanya tapi tetapi namun jika kalau apa siapa bagaimana kenapa mengapa ya yuk nya
    semua satu dua banyak sangat masih harus mau ingin buat bikin sih kok deh lah pun lagi kan nih tuh punya diri sendiri setiap hal cara
    orang hari selalu sering pernah mulai bahwa adalah merupakan menjadi membuat memiliki kembali terus tanpa antara hingga sampai the and of
    to a in is you your for it that this on with are be we our i my me as at or not but can just temanjourney teman journey coreitera link
    bio www com https http id psikolog psikologi""".split()
    d = load(); txt = d.caption.fillna("").map(lambda c: re.sub(r"[^a-z\s]", " ", re.sub(r"https?\S+|@\S+", " ", _text(c)).replace("#", " ")))
    v = TfidfVectorizer(stop_words=stop, min_df=3, max_df=0.4, ngram_range=(1, 2), sublinear_tf=True)
    X = v.fit_transform(txt); terms = np.array(v.get_feature_names_out())
    nmf = NMF(k, random_state=0, init="nndsvda", max_iter=800); W = nmf.fit_transform(X)
    return pd.DataFrame({"posts": np.bincount(W.argmax(1), minlength=k),
                         "top_terms": [", ".join(terms[c.argsort()[::-1][:10]]) for c in nmf.components_]})

if __name__ == "__main__":
    print("== Cost per follower by quarter"); print(cost_per_follower().round(2).to_string())
    d = posts()
    print("\n== Topic model (discovery)"); print(topic_model().to_string())
    for by in ["topic", "job", "type"]:
        print(f"\n== Scorecard by {by} (rates on organic posts only)")
        print(scorecard(d, by).sort_values("follows_per_1k_organic", ascending=False).round(2).to_string())
    print("\n== Follow model (negative binomial, rate ratios)"); print(follow_model(d).to_string())
    x = chat_lift(d)
    for by in ["topic", "job", "type"]:
        g = x.groupby(by).agg(posts=("obs", "size"), leads_d0_2=("obs", "sum"), expected=("exp", "sum"))
        g["lift"] = g.leads_d0_2 / g.expected; g["p"] = lift_pvalue(x, by)
        print(f"\n== Chat lift by {by} (IG leads day 0-2 vs expected; overlapping windows)"); print(g.round(2).sort_values("lift", ascending=False).to_string())
    print("\n== Leads with a campaign label"); print(campaign_leads().to_string())
    print("\n== Boost flag source", d.groupby(["boost_source", "boosted"]).size().to_dict())
    S = stories(); S = S[S.date >= "2026-01-01"]
    print("\n== Stories 2026:", len(S), "stories | reach", int(S.reach.sum()), "| median reach", S.reach.median(),
          "| replies", int(S.replies.sum()), "| follows", int(S.follows.sum()), "| link taps", int(S.link_taps.sum()),
          "| profile visits", int(S.profile_visits.sum()))

CAMPAIGNS = [  # (campaign, caption regex). First match wins, so the specific series come before the broad psychologist one.
  ("Halloween x lyfeat30s", r"halloween|lyfeat30s"),
  ("Podcast Metro TV / Medcom", r"metro ?tv|medcom|z-minded"),
  ("Tes penjurusan & minat bakat", r"penjurusan|minat bakat|careermaxxing"),
  ("TemanVolunteer & internship", r"volunteer|journey in teman journey|internship"),
  ("Mamaya x Teman Journey", r"mamaya"),
  ("Career Reading", r"career reading"),
  ("Telering (LPDP package)", r"telering"),
  ("Meaningful Journey stories", r"our teman,|meet valdi|meaningfuljourney|meaningful journey|krmysm"),
  # Only posts that feature a named TJ psychologist (intro, Q&A, expert video). Posts that merely end with a
  # "book teman psikolog journey" call to action are ordinary content and stay untagged.
  ("Psikolog Teman Journey", r"berkenalan dengan kak|kenalan yuk sama|teman psikolog by|m\. ?psi|@nblazalia|psikolog teman journey kak"),
]
def campaign(c):
    t = _text(c)
    return next((n for n, p in CAMPAIGNS if re.search(p, t)), None)

def campaign_scorecard():
    """Per B2C campaign: volume, reach, follows (all and organic-only rate), engagement, and IG chat lift (2026 posts)."""
    d = posts(); d["campaign"] = d.caption.map(campaign)
    # The 31 Jan 2026 Career Reading was held at Warung Mamaya, so its January promo posts belong to the Mamaya event.
    d.loc[d.campaign.eq("Career Reading") & (d.published < "2026-02-15"), "campaign"] = "Mamaya x Teman Journey"
    base = d[~d.boosted]; base_rate = 1000 * base.follows.sum() / base.reach.sum()
    g = scorecard(d[d.campaign.notna()], "campaign")
    g["follows_per_1k_all"] = 1000 * g.follows / d[d.campaign.notna()].groupby("campaign").reach.sum()
    g["vs_account_organic"] = g.follows_per_1k_organic / base_rate
    return g.join(campaign_chats(d)), base_rate, d

def campaign_chats(d, n=3000, seed=2):
    """IG chats on the days a campaign was live (union of day 0-2 after each of its 2026 posts, so posts published
    close together are not counted twice) vs the expected count at each month's daily rate. p: random sets of the
    same number of 2026 posts, two-sided."""
    ch = ig_chats()
    days = pd.date_range("2026-01-01", "2026-11-21")
    daily = ch.groupby(ch).size().reindex(days, fill_value=0)
    rate = daily.groupby(daily.index.to_period("M")).transform("mean")
    pos = {t: i for i, t in enumerate(days)}
    def lift(dates):
        idx = sorted({pos[t] + k for t in dates for k in range(3) if t in pos and pos[t] + k < len(days)})
        return daily.values[idx].sum(), rate.values[idx].sum(), len(idx)
    x = d[(d.date >= days[0]) & (d.date <= days[-1])]; all_dates = x.date.values
    rng = np.random.default_rng(seed); out = {}
    for k, g in x.dropna(subset=["campaign"]).groupby("campaign"):
        o, e, nd = lift(list(g.date)); real = o / e
        sims = []
        for _ in range(n):
            so, se, _n = lift(list(pd.to_datetime(rng.choice(all_dates, len(g), replace=False)))); sims.append(so / se)
        sims = np.array(sims)
        out[k] = {"posts_2026": len(g), "live_days": nd, "chats_obs": o, "chats_exp": round(e, 1), "chat_lift": o / e,
                  "p_chat": np.mean(np.abs(np.log(np.where(sims > 0, sims, 1e-9))) >= abs(np.log(real))) if real > 0 else np.nan}
    return pd.DataFrame(out).T

PEOPLE = [  # (person, role, caption regex). Public team members, partners and credited creators only; never clients.
  ("Aviva Lutfiana", "Psikolog TJ", r"aviva"),
  ("Laras Persitia", "Psikolog TJ", r"\blaras\b"),   # \b: not "selaras"
  ("Azalia Nabila", "Psikolog TJ", r"azalia|nblazalia|psi nabila|kak nabila\b"),
  ("Vania Sayyidah", "Psikolog TJ", r"vania|vaniasyy"),
  ("Ferdinan", "Psikolog TJ", r"ferdinan"),
  ("Ninette", "Psikolog TJ", r"ninette"),
  ("Ghaisa", "Psikolog TJ", r"kak ghaisa"),
  ("Rizqina", "Psikolog TJ", r"rizqina"),
  ("Nabila Aspasika Amanda", "Psikolog TJ", r"nabila aspasika"),
  ("Riskia (Kia)", "Psikolog & tim", r"riskia|riskiamurad|sukriananda|hijacked from kia"),   # one person: both surnames + IG takeover "Kia"
  ("Dian Wisnuwardhani", "Psikolog advisor", r"dian wisnu"),
  ("Bona Sardo", "Psikolog advisor", r"bona sardo"),
  ("Najmuddin Somadi", "Psikolog", r"najmuddin"),
  ("Megakasia Sudirman (lyfeat30s)", "Kolaborator", r"megakasia|lyfeat30s"),
  ("Dista", "Meaningful Journey", r"\bdista\b"),
  ("Valdi", "Meaningful Journey", r"\bvaldi\b"),
  ("Frans", "Meaningful Journey", r"\bfrans\b"),
  ("Reza", "Tim / volunteer", r"\breza\b"),
  ("Azka", "Tim / volunteer", r"\bazka\b"),
  ("Hafiza", "Tim / volunteer", r"hafiza"),
  ("@suaraberkelas", "Kreator (repost)", r"suaraberkelas"),
  ("@ghaisamrn / @ayoberani.cerita", "Kreator (repost)", r"ayoberani"),
  ("@louisang__", "Kreator (repost)", r"louisang"),
  ("@kulibicara", "Kreator (repost)", r"kulibicara"),
  ("@ninetpm", "Kreator (repost)", r"ninetpm"),
  ("@kw.ok", "Kreator (repost)", r"kw\.ok"),
  ("@kreazindo", "Kreator (repost)", r"kreazindo"),
  ("@imamomarsuleiman", "Kreator (kutipan)", r"imamomarsuleiman"),
]
PEOPLE_AD_LEADS = {"Vania Sayyidah": ["Q&A Psikolog (Psi Vania)", "Tes Penjurusan (Psi Vania)"],
                   "Azalia Nabila": ["Perkenalan - Psi Nabila"], "Ferdinan": ["Burn Out (Psi Ferdinan)"]}

def people_scorecard():
    """Per person named in captions: posts, reach, follows (all and from boosted posts), IG chats on the days their
    2026 posts were live (day 0-2, overlapping days counted once) and chats from ad campaigns labelled with their name.
    A post naming two people counts for both. Descriptive only: no claim about cause."""
    d = posts(); t = d.caption.fillna("").map(_text)
    L = leads(); ch = ig_chats()
    daily = ch.groupby(ch).size()
    rows = []
    for name, role, pat in PEOPLE:
        g = d[t.str.contains(pat)]
        if g.empty: continue
        live = {x + pd.Timedelta(days=k) for x in g.date[g.date >= "2026-01-01"] for k in range(3)}
        lab = L[L.campaign.isin(PEOPLE_AD_LEADS.get(name, []))]
        rows.append({"person": name, "role": role, "posts": len(g), "boosted_posts": int(g.boosted.sum()),
                     "reach": g.reach.sum(), "follows": g.follows.sum(), "follows_boosted": g.follows[g.boosted].sum(),
                     "chats_live_days": int(daily.reindex(sorted(live), fill_value=0).sum()) if live else 0,
                     "ad_chats_labelled": len(lab), "ad_forms": int((lab.form == "Ya").sum())})
    return pd.DataFrame(rows).set_index("person").sort_values("follows", ascending=False)

# ------------------------------------------------------------------ Opening lines and content recipes
# Instagram shows about the first 125 characters of a caption before "more". HOOKS label that opening, first match wins.
FEEL = r"cemas|takut|lelah|capek|burnout|burn out|overthinking|insecure|bingung|sedih|kesepian|sendirian|berat|hampa|stres|khawatir|galau|tertinggal|gagal|marah|kecewa|ragu"
HOOKS = [
  ("Pengumuman / event", r"^\s*\[|webinar|career reading|d-\d|register|pendaftaran|open recruitment|hiring|volunteer|\bwib\b|sabtu|minggu, \d|this weekend|halloween|telering|podcast|our teman|journey in teman"),
  ("Salam / hari besar", r"^\s*(selamat|terima kasih|halo|hai|untuk bapak|untuk ibu|lebaran|dear)"),
  ("Pertanyaan + perasaan", None),     # question that also names a feeling
  ("Pertanyaan", None),
  ("Pernyataan + perasaan", None),     # statement that names a feeling
  ("Angka / riset", r"\d+ ?%|data menunjukkan|riset|studi|penelitian|research"),
  ("Pernyataan", None),
]
QWORD = r"\?|^\s*(apa|apakah|kenapa|mengapa|gimana|bagaimana|pernah|siapa|kapan|sudah siap|masih)\b"
def opening(c):
    t = _text(c).strip()
    first = re.split(r"\n", t)[0] if t else ""
    o = first if len(first) >= 40 else t[:125]          # very short first lines read together with the next line
    o = o[:125]
    if re.search(HOOKS[0][1], o): return HOOKS[0][0]
    if re.search(HOOKS[1][1], o): return HOOKS[1][0]
    q, f = bool(re.search(QWORD, o)), bool(re.search(FEEL, o))
    if q and f: return "Pertanyaan + perasaan"
    if q: return "Pertanyaan"
    if f: return "Pernyataan + perasaan"
    if re.search(HOOKS[5][1], o): return "Angka / riset"
    return "Pernyataan"

def post_windows(d):
    """Per post (2026 only): IG chats and IG forms on day 0-2, and the expected numbers at that month's daily rate."""
    L = leads(); ig = L[L.source.eq("Instagram")]
    days = pd.date_range("2026-01-01", "2026-11-21")
    out = {}
    for k, s in [("chat", ig_chats()), ("form", ig[ig.form.eq("Ya")].date.dt.normalize())]:
        daily = s.groupby(s).size().reindex(days, fill_value=0)
        rate = daily.groupby(daily.index.to_period("M")).mean()
        x = d[(d.date >= days[0]) & (d.date <= days[-1])]
        out[f"{k}_obs"] = pd.Series([daily.loc[t:t + pd.Timedelta(days=2)].sum() for t in x.date], index=x.index)
        out[f"{k}_exp"] = pd.Series([3 * rate[t.to_period("M")] for t in x.date], index=x.index)
    return pd.DataFrame(out)

def group_drivers(d, masks, n=4000, seed=3):
    """For each named boolean mask over posts: organic follows per 1k reach vs the account (permutation p), chat lift and
    form lift on 2026 posts (day 0-2 windows; permutation p for chats). Same logic as keyword_drivers, for any grouping."""
    o = ((~d.boosted) & (d.reach > 0)).values; F, R = d.follows.values, d.reach.values; base = F[o].sum() / R[o].sum()
    w = post_windows(d); inw = d.index.isin(w.index); w = w.reindex(d.index)
    co, ce, fo, fe = (w[c].values for c in ["chat_obs", "chat_exp", "form_obs", "form_exp"])
    idx, widx = np.where(o)[0], np.where(inw)[0]; rng = np.random.default_rng(seed)
    p2 = lambda sims, real: np.mean(np.abs(np.log(sims + 1e-9)) >= abs(np.log(real + 1e-9)))
    rows = []
    for name, m in masks.items():
        m = np.asarray(m); mo, mw = m & o, m & inw
        if mo.sum() < 3 or mw.sum() < 3: continue
        rf = F[mo].sum() / R[mo].sum() / base; lc = co[mw].sum() / ce[mw].sum()
        sf = np.array([F[s].sum() / R[s].sum() / base for s in (rng.choice(idx, mo.sum(), replace=False) for _ in range(n))])
        sc = np.array([co[s].sum() / ce[s].sum() for s in (rng.choice(widx, mw.sum(), replace=False) for _ in range(n))])
        rows.append({"group": name, "posts": int(m.sum()), "organic_posts": int(mo.sum()), "follows_per_1k": 1000 * rf * base,
                     "vs_account": rf, "p_follow": p2(sf, rf), "posts_2026": int(mw.sum()), "chat_lift": lc, "p_chat": p2(sc, lc),
                     "forms_obs": int(fo[mw].sum()), "form_lift": fo[mw].sum() / fe[mw].sum()})
    return pd.DataFrame(rows).set_index("group")

def opening_scorecard():
    d = posts(); d["opening"] = d.caption.map(opening)
    return group_drivers(d, {h: (d.opening == h).values for h, _ in HOOKS}), d

CAREER_CONFUSION = r"bingung|jurusan|salah jurusan|tidak tahu mau|nggak tahu mau|arah karier|arah karir|quarter"
def post_items(d):
    """Each post as a set of items (format, topic, caption job, opening, keyword families, psychologist named, weekend,
    caption length). Used for frequent-itemset mining."""
    t = d.caption.fillna("").map(_text); op = d.caption.map(opening)
    psy = "|".join(p for _, r, p in PEOPLE if r.startswith("Psikolog"))
    long_ = t.str.len() > t.str.len().median()
    items = []
    for i in range(len(d)):
        s = {f"format: {d.type.iat[i]}", f"topik: {d.topic.iat[i]}", f"tugas: {d.job.iat[i]}", f"pembuka: {op.iat[i]}",
             "caption panjang" if long_.iat[i] else "caption pendek", "akhir pekan" if d.date.iat[i].dayofweek >= 5 else "hari kerja"}
        for k, p in KEYWORD_FAMILIES.items():
            if re.search(p, t.iat[i]): s.add("kata: " + k.split(" (")[0])
        if re.search(CAREER_CONFUSION, t.iat[i]): s.add("kata: Bingung arah / jurusan")
        if re.search(psy, t.iat[i]): s.add("psikolog disebut")
        items.append(frozenset(s))
    return items

def frequent_itemsets(items, min_count, max_len=3):
    """Every item combination (up to max_len) found in at least min_count posts. Exhaustive level-wise search; gives the
    same itemsets as FP-Growth at this size (about 60 items, 260 posts)."""
    from itertools import combinations
    cnt = {}
    for s in items:
        for x in s: cnt[frozenset([x])] = cnt.get(frozenset([x]), 0) + 1
    freq = {k: v for k, v in cnt.items() if v >= min_count}; level = list(freq)
    for L_ in range(2, max_len + 1):
        singles = sorted({x for k in level for x in k})
        cand = {frozenset(c) for k in level for x in singles if x not in k for c in [k | {x}]
                if all(frozenset(sub) in freq for sub in combinations(c, L_ - 1))}
        nxt = {c: sum(c <= s for s in items) for c in cand}
        nxt = {k: v for k, v in nxt.items() if v >= min_count}; freq.update(nxt); level = list(nxt)
    return freq

from scipy.stats import hypergeom
def recipe_rules(min_count=10, max_len=3):
    """Association rules {items} -> outcome. Outcomes: 'follow' = organic post in the top quarter of follows per 1k reach;
    'chat' = 2026 post whose day 0-2 IG chats are at least 1.5x expected. Lift = P(outcome | items) / P(outcome).
    Holdout: rules are found on posts before 2026-07-01 and checked on posts from 2026-07-01."""
    d = posts(); items = post_items(d); w = post_windows(d)
    o = (~d.boosted) & (d.reach > 0)
    # Shrink each post's rate toward the account rate (a 1,000-reach prior), so a 1-follow post with 90 reach is not "top".
    base_r = d.follows[o].sum() / d.reach[o].sum(); rate = (d.follows + base_r * 1000) / (d.reach + 1000)
    y_f = (rate >= rate[o].quantile(0.75)) & o
    y_c = pd.Series(False, index=d.index); y_c[w.index] = w.chat_obs >= 1.5 * w.chat_exp
    out = []
    for outcome, pool, y in [("follow", o, y_f), ("chat", d.index.isin(w.index), y_c)]:
        pool = np.asarray(pool); idx = np.where(pool)[0]
        its = [items[i] for i in idx]; yy = y.values[idx]; early = (d.date.values[idx] < np.datetime64("2026-07-01"))
        base = yy.mean()
        for k, n in frequent_itemsets(its, min_count, max_len).items():
            has = np.array([k <= s for s in its]); hits = yy[has].sum()
            e, l = has & early, has & ~early
            out.append({"outcome": outcome, "items": " + ".join(sorted(k)), "size": len(k), "posts": int(n), "hits": int(hits),
                        "confidence": hits / n, "lift": hits / n / base, "base": base,
                        "posts_early": int(e.sum()), "lift_early": (yy[e].mean() / yy[early].mean()) if e.sum() else np.nan,
                        "posts_late": int(l.sum()), "lift_late": (yy[l].mean() / yy[~early].mean()) if l.sum() else np.nan,
                        "p": hypergeom.sf(hits - 1, len(yy), yy.sum(), n) if hits >= n * base else hypergeom.cdf(hits, len(yy), yy.sum(), n)})
    return pd.DataFrame(out)

def recipes(r=None, min_lift=1.5, max_lift_bad=0.5):
    """Pick rules a content team can use: both halves of the year point the same way (lift >= 1.2, or <= 0.8 for 'avoid'),
    at least 3 posts in each half, and a larger combination is kept only if it beats every smaller one inside it by 0.2."""
    r = recipe_rules() if r is None else r
    good = r[(r.lift >= min_lift) & (r.lift_early >= 1.2) & (r.lift_late >= 1.2)]
    bad = r[(r.lift <= max_lift_bad) & (r.lift_early <= 0.8) & (r.lift_late <= 0.8)]
    keep = []
    for x in (good, bad):
        x = x[(x.posts_early >= 3) & (x.posts_late >= 3)].copy()
        x["set"] = x["items"].str.split(" + ").map(frozenset)
        for oc, g in x.groupby("outcome"):
            for i, row in g.iterrows():
                subs = g[g.set.map(lambda s: s < row.set)]
                better = (row.lift - subs.lift >= 0.2) if row.lift >= 1 else (subs.lift - row.lift >= 0.2)
                if subs.empty or better.all(): keep.append(i)
    return r.loc[keep].sort_values(["outcome", "lift"], ascending=[True, False])
