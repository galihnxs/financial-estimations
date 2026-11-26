"""Instagram DM funnel for @temanjourney_id (2026): how many people really message us, what they want, how far each
conversation gets (reply -> price/info -> WhatsApp or booking link -> booked), how fast the admin replies, and which
posts start DMs. Source: the Meta 'Your Instagram activity > Messages' download (private, outside the repo).
Privacy: display names, phone numbers and emails are never stored. Names are dropped after an optional one-way hash
used only to match bookings; texts are redacted before any sample is printed. Output tables go to raw/_confidential/.
Run: python -I dm_funnel.py
"""
import glob, hashlib, json, re, unicodedata
from pathlib import Path
import numpy as np, pandas as pd

ROOT = Path(__file__).resolve().parents[1]
DM = Path.home() / "Downloads/instagram-temanjourney_id-2026-11-25-7ZUZFzst/your_instagram_activity/messages"
OUT = ROOT / "raw/_confidential"
YEAR = 2026

PHONE = re.compile(r"(?:\+?62|\b0)[\s-]?8[\d\s-]{7,13}\d")
EMAIL = re.compile(r"\S+@\S+\.\w+")
URL = re.compile(r"https?://\S+|\b(?:wa\.me|bit\.ly|linktr\.ee)/\S+", re.I)


def fix(s):
    """Meta writes UTF-8 bytes as latin-1 escapes."""
    try: return s.encode("latin1").decode("utf8")
    except Exception: return s or ""


def norm_name(s):
    s = unicodedata.normalize("NFKD", fix(s)).encode("ascii", "ignore").decode().lower()
    return " ".join(re.findall(r"[a-z]+", s))


def hname(s):
    return hashlib.sha256(("tj-dm|" + norm_name(s)).encode()).hexdigest()[:16]


def redact(t, names=()):
    t = URL.sub(lambda m: "[LINK:" + re.sub(r"^https?://(www\.)?", "", m.group(0)).split("/")[0] + "]", t)
    t = PHONE.sub("[HP]", EMAIL.sub("[EMAIL]", t))
    t = re.sub(r"^\S+(?: \S+){0,3} (mengirim lampiran|liked a message|replied to an ad)", r"[NAMA] \1", t)
    t = re.sub(r"\b((?i:aku|saya|namaku|nama saya|i am|i'm|kak|ka|kakak|mba|mbak|mas|bu|pak|dengan))\s+([A-Z][\w.]+(?:\s+[A-Z][\w.]+)*)", r"\1 [NAMA]", t)
    for n in names:
        for w in norm_name(n).split():
            if len(w) > 2: t = re.sub(rf"\b{re.escape(w)}\b", "[NAMA]", t, flags=re.I)
    return t


def load():
    """One row per message, de-identified. Thread id is the folder hash, sender is 'tj' or 'them'."""
    files = glob.glob(str(DM / "*/*/message_*.json"))
    raw = [(f, json.load(open(f))) for f in files]
    from collections import Counter
    me = Counter(p["name"] for _, d in raw for p in d["participants"]).most_common(1)[0][0]
    rows, people = [], {}
    for f, d in raw:
        tid = hashlib.sha256(f.split("/")[-2].encode()).hexdigest()[:10]
        others = [p["name"] for p in d["participants"] if p["name"] != me]
        people[tid] = {"box": f.split("/")[-3], "n_people": len(others), "hname": hname(others[0]) if others else None,
                       "_toks": frozenset(norm_name(others[0]).split()) if others else frozenset()}
        for m in d["messages"]:
            sh = m.get("share", {}) or {}
            raw_t = fix(m.get("content", "")) + " " + sh.get("link", "")
            rows.append({"tid": tid, "ts": pd.Timestamp(m["timestamp_ms"], unit="ms", tz="UTC").tz_convert("Asia/Jakarta").tz_localize(None),
                         "who": "tj" if m.get("sender_name") == me else "them",
                         "text": redact(fix(m.get("content", "")), others + [me]),
                         "share": sh.get("link", ""), "share_text": redact(fix(sh.get("share_text", "")), others),
                         "phone": bool(PHONE.search(raw_t)), "links": " ".join(sorted(set(
                             re.sub(r"^(https?://)?(www\.)?", "", u).split("?")[0].lower()[:40] for u in URL.findall(raw_t)))),
                         "photo": "photos" in m or "videos" in m, "reacted": bool(m.get("reactions"))})
    msgs = pd.DataFrame(rows).sort_values(["tid", "ts"]).reset_index(drop=True)
    return msgs, pd.DataFrame(people).T


# ---------- purpose of each thread ----------
RULES = [  # (purpose, who's text to search, regex). First match wins, in this order.
    ("Rekrutmen", "any", r"melamar|tugas utama|durasi kerja|volunt|volunter|associate psycholog|open hiring|we are hiring|open recruitment"
                         r"|lowongan|magang|intern|\bwf[oh]\b|apply|\bcv\b|portofolio|bergabung (bersama|sebagai)|fee psikolog"),
    ("B2B & kolaborasi", "any", r"izin memperkenalkan diri|kolaborasi|kerja ?sama|partnership|media partner|sponsor|proposal|panitia|\bbem\b"
                         r"|himpunan|sekolah|\bsman?\b|\bsmk\b|kampus|universitas|perusahaan|instansi|karyawan|pelatihan|training|endorse"
                         r"|buku tahunan|barter|kafe|cafe|venue|tebet"),
    ("Rekrutmen", "them", r"daftar(?! harga)|lamaran|\bsip\b|str\b|melamar"),
    ("Layanan (konseling, asesmen, event)", "any", r"konseling|curhat|career compass|asesmen|assessment|coreitera\.com/care|wellness check|banyak orang datang ke kami"
                         r"|psikolog|sesi|berjeda|career reading|careermaxxing|loket|tiket|webinar|workshop|kelas|tes minat|bakat|\bmbti\b|harga|biaya|berapa"),
    ("Tanya iklan, produk belum jelas", "them", r"can i get more info|ada info selengkapnya|info lebih lengkap|replied to an ad|^\s*info\b"),
    ("Bagikan konten / reaksi", "them", r"mengirim lampiran|liked a message|reacted|^\W*$"),
]
SYSTEM = re.compile(r"replied to an ad|created the group|liked a message|left the group|added .* to the group", re.I)
PRODUCT = [("Career Reading 2026 (event)", r"career reading 2026|loket"), ("CareerMaxxing", r"careermaxxing"),
           ("Career Reading 1-on-1", r"career reading: 1-on-1|career reading"), ("Wellness Check-in", r"wellness check"),
           ("Paket Berjeda", r"berjeda"), ("Career Compass / asesmen", r"career compass|coreitera\.com(?!/care)|asesmen|assessment|minat|bakat"),
           ("Konseling", r"konseling|psikolog|curhat|coreitera\.com/care|banyak orang datang ke kami|sesi"), ("Webinar / kelas", r"webinar|kelas|workshop|event|tiket")]
ICE = re.compile(r"can i get more info|ada info selengkapnya", re.I)
PRICE = re.compile(r"\brp\.?\s?\d|\d{2,3}[.,]?000\b|\d+\s?(rb|ribu|k)\b|harga|biaya|investasi", re.I)
HANDOFF_LINK = re.compile(r"wa\.me|whatsapp|coreitera\.com/care|bit\.ly|loket|forms\.gle|docs\.google|linktr", re.I)


def threads(m, t):
    """One row per thread with any 2026 message: who started it, purpose, funnel stages, reply time, trigger."""
    out = []
    for tid, g in m.groupby("tid", sort=False):
        g26 = g[g.ts.dt.year.eq(YEAR)]
        if g26.empty: continue
        them = g[g.who.eq("them")]; tj = g[g.who.eq("tj")]
        f0 = them.ts.min()
        w = g[g.ts <= f0 + pd.Timedelta(days=3)] if pd.notna(f0) else g.head(3)   # opening exchange only: later blasts
        txt = {"any": " ".join(w.text) + " " + " ".join(w.share_text) + " " + " ".join(w.links),   # to old contacts
               "them": " ".join(w[w.who.eq("them")].text)}                                          # would mislabel it
        product = next((p for p, rx in PRODUCT if re.search(rx, txt["any"], re.I)), "Belum jelas")
        purpose = next((p for p, w, rx in RULES if re.search(rx, txt[w], re.I)), "Lainnya")
        if purpose == "Bagikan konten / reaksi" and them.text.str.len().gt(0).sum() == 0 and len(them) == 0: purpose = "Lainnya"
        f_in = them.ts.min()
        after = tj[tj.ts > f_in] if pd.notna(f_in) else tj.iloc[0:0]
        rep = after.ts.min()
        price = after.text.str.contains(PRICE).any()
        hand = after[after.phone | after.links.str.contains(HANDOFF_LINK) | after.text.str.contains(r"\bwa\b|whatsapp|\[HP\]", case=False)]
        hand_t = hand.ts.min()
        them_after_hand = them[them.ts > hand_t] if pd.notna(hand_t) else them.iloc[0:0]
        first_them = them.iloc[0] if len(them) else None
        ad = g.text.str.contains("replied to an ad").any() or them.text.str.contains(ICE).any()
        trig = ("Iklan (click-to-message)" if ad else
                "Bagikan post/reel" if first_them is not None and re.search(r"instagram\.com/(p|reel)/", first_them.share) else
                "Balas story" if first_them is not None and "/stories/" in first_them.share else
                "Ketik langsung" if first_them is not None else "TJ yang mulai")
        sc = re.search(r"instagram\.com/(?:p|reel)/([\w-]+)", " ".join(them.share)) if len(them) else None
        out.append({"tid": tid, "box": t.loc[tid, "box"], "group": t.loc[tid, "n_people"] > 1, "hname": t.loc[tid, "hname"],
            "first_ts": g.ts.min(), "first_in": f_in, "started_by": "them" if g.iloc[0].who == "them" else "tj",
            "purpose": purpose, "produk": product, "trigger": trig, "shortcode": sc.group(1) if sc else None,
            "n_them": len(them), "n_tj": len(tj), "typed_them": int(them.text.str.len().gt(0).sum() - them.text.str.contains("mengirim lampiran|liked a message|^Reacted").sum()),
            "replied": pd.notna(rep), "reply_h": (rep - f_in).total_seconds() / 3600 if pd.notna(rep) else np.nan,
            "price": bool(price), "handoff": pd.notna(hand_t), "handoff_ts": hand_t,
            "handoff_phone": bool(hand.phone.any()), "handoff_links": " ".join(hand.links),
            "them_after_handoff": len(them_after_hand), "last_who": g.iloc[-1].who,
            "last_stage": None})
    d = pd.DataFrame(out)
    d["prospect"] = d.purpose.isin(["Layanan (konseling, asesmen, event)", "Tanya iklan, produk belum jelas"]) & d.first_in.notna()
    d["new_2026"] = d.first_in.dt.year.eq(YEAR)
    return d


def stages(d):
    """Funnel of 2026 prospect threads: message -> reply -> price/info -> WA/booking link -> they reply after the link."""
    p = d[d.prospect & d.new_2026]
    s = pd.Series({"1 Pesan masuk": len(p), "2 Dibalas admin": p.replied.sum(), "3 Harga/info dikirim": (p.replied & p.price).sum(),
                   "4 Diarahkan ke WA/link": p.handoff.sum(), "5 Membalas setelah link": (p.them_after_handoff > 0).sum()})
    return s


def monthly(d):
    import funnel
    L = funnel.leads(); ig = L[L.source.eq("Instagram") & L.date.dt.year.eq(YEAR)]
    n = d[d.new_2026]
    t = pd.DataFrame({"dm_all_inbound": n.groupby(n.first_in.dt.to_period("M")).size(),
                      "dm_prospect": n[n.prospect].groupby(n.first_in.dt.to_period("M")).size(),
                      "dm_handoff": n[n.prospect & n.handoff].groupby(n.first_in.dt.to_period("M")).size(),
                      "tracker_ig": ig.groupby(ig.date.dt.to_period("M")).size()}).fillna(0).astype(int)
    t.loc["Total"] = t.sum()
    return t


def bookings(path=OUT / "Counseling_sessions_2026.xlsx"):
    """2026 counseling sessions as (name tokens, date, category). Tokens stay in memory; nothing with names is written."""
    x = pd.ExcelFile(path); rows = []
    for sh in x.sheet_names:
        fr = x.parse(sh)
        nm = next((c for c in fr.columns if str(c).strip().lower() == "nama klien"), None)
        dt = next((c for c in fr.columns if str(c).strip().lower().startswith("tanggal")), None)
        kt = next((c for c in fr.columns if "kategori" in str(c).lower()), None)
        if nm is None or dt is None: continue
        for _, r in fr.iterrows():
            toks = frozenset(norm_name(r[nm]).split()) if pd.notna(r[nm]) else frozenset()
            if toks: rows.append({"toks": toks, "date": pd.to_datetime(r[dt], errors="coerce"), "kategori": r[kt] if kt else None})
    return pd.DataFrame(rows)


def purchases(path=OUT / "CoreItera_Income_Recap_2026-11-25.xlsx"):
    """Paid CoreItera orders (Career Compass, counseling via coreitera.com/care) as (name tokens, date, package)."""
    fr = pd.read_excel(path)
    fr = fr[fr["Payment Status"].astype(str).str.lower().str.contains("paid|success|settle|lunas", na=False) | fr["Real Paid Amount"].fillna(0).gt(0)]
    out = pd.DataFrame({"toks": fr["User Name"].map(lambda v: frozenset(norm_name(v).split()) if pd.notna(v) else frozenset()),
                        "date": pd.to_datetime(fr["Paid At"].fillna(fr["Created At"]), errors="coerce"),
                        "kategori": fr["Package"], "amount": fr["Real Paid Amount"], "channel": fr["Acquisition Channel"]})
    return out[out.toks.map(len) > 0]


def match_bookings(d, t, b):
    """A DM thread matches a booking when the display name and client name share 2+ name words (or the whole name when
    one of them is a single word of 4+ letters) and the session is on or after the first DM. Returns days to booking."""
    def ok(a, c):
        common = {w for w in a & c if len(w) > 2}
        return len(common) >= 2 or (len(common) == 1 and min(len(a), len(c)) == 1 and len(next(iter(common))) >= 4)
    res = {}
    for _, r in d.iterrows():
        a = t.loc[r.tid, "_toks"]
        hit = b[[ok(a, c) for c in b.toks]]
        hit = hit[hit.date >= r.first_ts.normalize() - pd.Timedelta(days=1)]
        res[r.tid] = (hit.date.min() - r.first_ts.normalize()).days if len(hit) else np.nan
    return pd.Series(res).reindex(d.tid).values


def first_reply_test(m, d):
    """Ad ice-breaker threads only (the person said nothing else before our first reply): does a link or phone number
    in our first reply change whether they write again? Logit with product group and quarter held equal."""
    import statsmodels.formula.api as smf
    p = d[d.new_2026 & d.prospect & d.trigger.str.startswith("Iklan")]
    tj = m[m.who.eq("tj") & ~m.text.str.contains(SYSTEM)]; res = []
    for r in p.itertuples():
        g = m[m.tid.eq(r.tid)]; t1 = tj[(tj.tid == r.tid) & (tj.ts > r.first_in)]
        if t1.empty: continue
        f = t1.iloc[0]; before = g[(g.who == "them") & (g.ts < f.ts)]
        if not before.text.str.contains(r"can I get more info|ada info selengkapnya|mengirim lampiran|^$", case=False).all(): continue
        res.append(dict(cont=int(((g.who == "them") & (g.ts > f.ts) & g.text.str.len().gt(0)).any()), link=int(bool(f.phone or f.links)),
                        prod=r.produk if r.produk in ("Career Reading 2026 (event)", "Career Compass / asesmen") else "lain", q=r.first_in.quarter))
    x = pd.DataFrame(res); fit = smf.logit("cont ~ link + C(prod) + C(q)", x).fit(disp=0)
    return x.groupby(["prod", "link"]).cont.agg(["size", "mean"]), np.exp(fit.params["link"]), fit.pvalues["link"]


def quarterly(d):
    """Ad spend per chat by quarter, with DM prospects added to the lead tracker. 'lo' assumes every tracker lead in a
    month was also a DM prospect, 'hi' assumes only the DM hand-offs could overlap with the tracker."""
    import ads
    mon = monthly(d).drop("Total"); mon.index = pd.PeriodIndex(mon.index, freq="M")
    s = ads.spend(); s = s[~s.topup & s.date.dt.year.eq(YEAR)]; mon["spend"] = s.groupby(s.date.dt.to_period("M")).amount.sum()
    mon["lo"] = mon[["dm_prospect", "tracker_ig"]].max(axis=1)
    mon["hi"] = mon.dm_prospect + mon.tracker_ig - np.minimum(mon.dm_handoff, mon.tracker_ig)
    q = mon.groupby(mon.index.quarter).sum()
    q["rp_tracker"] = q.spend / q.tracker_ig; q["rp_lo"] = q.spend / q.hi; q["rp_hi"] = q.spend / q.lo
    return q


def questions(m, d):
    Q = {"Harga / biaya": r"harga|biaya|berapa|brp|\bfee\b|price|\d+k\b|murah|mahal",
         "Isi layanan / dapat apa": r"dapat apa|dapet apa|termasuk|include|apa (saja|aja)|bedanya|perbedaan|maksudnya|1on1|1 on 1",
         "Jadwal / slot / tanggal": r"jadwal|slot|tanggal|kapan|jam berapa|hari apa|available|kosong",
         "Online / offline / lokasi": r"online|offline|lokasi|dimana|di mana|alamat|zoom|tempat",
         "Cara daftar / bayar": r"daftar|cara (ikut|beli|pesan|booking|bayar)|booking|transfer|pembayaran|link|form",
         "Untuk siapa": r"cocok|untuk (siapa|umum|mahasiswa|pelajar)|usia|umur|mahasiswa|fresh ?grad"}
    p = d[d.new_2026 & d.prospect]
    t = m[m.who.eq("them") & m.tid.isin(p.tid) & m.text.str.len().gt(0)
          & ~m.text.str.contains("mengirim lampiran|liked a message|^Reacted|can I get more info|ada info selengkapnya", case=False)]
    th = t.groupby("tid").text.apply(" ".join)
    return len(th), pd.Series({k: int(th.str.contains(v, case=False).sum()) for k, v in Q.items()})


if __name__ == "__main__":
    pd.set_option("display.width", 220)
    m, t = load(); d = threads(m, t); d = d[d.first_in.notna()].copy()
    d["buy"] = (pd.Series(match_bookings(d, t, purchases())).le(60) | pd.Series(match_bookings(d, t, bookings())).le(60)).values
    d.drop(columns=["hname"]).to_csv(OUT / "dm_threads_2026.csv", index=False)   # no names, texts or numbers
    n = d[d.new_2026]; p = n[n.prospect]
    print("== Purpose of 2026 inbound threads"); print(n.purpose.value_counts().to_string())
    print("\n== Month: DM vs lead tracker"); print(monthly(d).to_string())
    print("\n== Funnel"); print(stages(d).to_string())
    print("\n== Per product"); print(p.groupby("produk").agg(n=("tid", "size"), replied=("replied", "sum"), price=("price", "sum"),
          link=("handoff", "sum"), wrote_after_link=("them_after_handoff", lambda x: (x > 0).sum()), paid_order=("buy", "sum")).to_string())
    print("\nTrigger:", p.trigger.value_counts().to_dict(), "| first reply median min:", round(p.reply_h.median() * 60))
    k, q = questions(m, d); print(f"\n== Questions in {k} prospect threads with typed text"); print(q.sort_values(ascending=False).to_string())
    tab, orr, pv = first_reply_test(m, d); print("\n== Link in first reply"); print(tab.round(2).to_string()); print(f"OR {orr:.2f}, p {pv:.3f}")
    print("\n== Quarterly cost per chat"); print(quarterly(d).round(0).to_string())
    mo = monthly(d).drop("Total")   # counts only, safe to keep next to the deck charts
    mo["combined_hi"] = mo.dm_prospect + mo.tracker_ig - np.minimum(mo.dm_handoff, mo.tracker_ig)
    mo.to_csv(ROOT / "deck/charts/dm_monthly.csv", index_label="month")
