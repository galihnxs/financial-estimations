"""Charts for the strategy deck (Bahasa labels), drawn with matplotlib from the live analysis.
Run: python -I -W ignore deck_charts.py  ->  ../deck/charts/*.png
Each chart answers one question and is sized to its slot in build_deck.py (inches).

Palette (validated with the dataviz validator, light surface, CVD dE >= 21):
  ORG  9B3809  organic / the thing we recommend
  PAID 4A64A8  boosted posts and ad money (a stronger step of the brand blue; 5A6D93 fails the chroma floor)
  CTX  C9C2B8  context marks (no identity), never used for a series that needs telling apart
One axis per chart: measures of different scale are drawn as stacked small multiples, never a dual axis."""
import sys, pathlib; sys.path.insert(0, str(pathlib.Path(__file__).parent))
import numpy as np, pandas as pd, warnings; warnings.filterwarnings("ignore")
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter, NullFormatter, FixedLocator
import content as C
from ads import spend

OUT = pathlib.Path(__file__).resolve().parents[1] / "deck" / "charts"; OUT.mkdir(parents=True, exist_ok=True)
ORG, PAID, CTX = "#9B3809", "#4A64A8", "#C9C2B8"
INK, MUTED, GRID, SURF = "#2B1A14", "#6B5A50", "#E9E4DD", "#FFFFFF"
plt.rcParams.update({"font.family": "Helvetica Neue", "font.size": 12, "axes.edgecolor": GRID, "axes.linewidth": 0.8,
                     "axes.labelcolor": MUTED, "xtick.color": MUTED, "ytick.color": MUTED, "text.color": INK,
                     "axes.spines.top": False, "axes.spines.right": False, "xtick.major.size": 0, "ytick.major.size": 0,
                     "axes.grid": False, "grid.color": GRID, "grid.linewidth": 0.8, "legend.frameon": False,
                     "figure.facecolor": SURF, "figure.constrained_layout.use": True, "axes.facecolor": SURF, "savefig.facecolor": SURF})
MON = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"]
rp = lambda v: f"Rp{v:,.0f}".replace(",", ".")
de = lambda v, n=1: f"{v:.{n}f}".replace(".", ",")

def save(fig, name):
    fig.savefig(OUT / f"{name}.png", dpi=220); plt.close(fig); print("saved", name)

def ygrid(ax): ax.yaxis.grid(True); ax.set_axisbelow(True); ax.spines["left"].set_visible(False)
def xgrid(ax): ax.xaxis.grid(True); ax.set_axisbelow(True); ax.spines["bottom"].set_visible(False)

d = C.posts(); d["fpk"] = 1000 * d.follows / d.reach
d["m"] = d.published.dt.to_period("M")
org = d[~d.boosted & (d.reach > 0)]
TOPIC_ID = {"Parenting & child": "Anak & orang tua", "Work stress & burnout": "Burnout & stres kerja",
            "Career & study direction": "Karier & jurusan", "Self-worth & emotions": "Harga diri & emosi",
            "Psychologist & service intro": "Kenalan psikolog", "Events & media": "Acara & media",
            "Love & relationships": "Cinta & hubungan", "B2B & institutions": "B2B & institusi",
            "Hiring & volunteer": "Rekrutmen", "Seasonal & greetings": "Ucapan & musiman", "Other / untagged": "Lainnya"}
JOB_ID = {"Educate": "Mengajari", "Ask / discuss": "Mengajak cerita", "Reflect / feel": "Refleksi / perasaan",
          "Sell / book": "Menjual", "Recruit": "Rekrutmen"}
FMT_ID = {"Reel": "Reels", "Carousel": "Carousel", "Gambar": "Gambar tunggal"}

# ------------------------------------------------------------------ 1. Monthly trend, three stacked panels
def monthly():
    months = pd.period_range("2025-07", "2026-11", freq="M")
    med = org.groupby("m").reach.median().reindex(months)
    fo = org.groupby("m").follows.sum().reindex(months, fill_value=0)
    fb = d[d.boosted].groupby("m").follows.sum().reindex(months, fill_value=0)
    s = spend(); s = s[~s.topup]; sp = s.groupby(s.date.dt.to_period("M")).amount.sum().reindex(months, fill_value=0) / 1e6
    x = np.arange(len(months))
    fig, axs = plt.subplots(3, 1, figsize=(12.1, 4.75), sharex=True, gridspec_kw={"height_ratios": [1, 1.25, 0.8]})
    for ax in axs:
        for lo, hi in [(5.5, 11.5)]: ax.axvspan(lo, hi, color="#F7F2EA", zorder=0, lw=0)
    a = axs[0]; ygrid(a)
    a.plot(x, med.values, color=ORG, lw=2, marker="o", ms=4.5, mfc=ORG, mec=SURF, mew=1.2)
    a.set_ylim(0, med.max() * 1.25); a.yaxis.set_major_locator(FixedLocator([0, 1000, 2000]))
    a.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v/1000:.0f}rb" if v else "0"))
    a.set_title("Median jangkauan organik per post", loc="left", fontsize=12, color=INK, fontweight="bold", pad=4)
    a.annotate(f"{med.iloc[-3]:,.0f}".replace(",", "."), (x[-3], med.iloc[-3]), xytext=(0, 7), textcoords="offset points",
               ha="center", fontsize=11, color=INK)
    a = axs[1]; ygrid(a)
    a.bar(x, fo.values, 0.72, color=ORG, label="Dari post organik", edgecolor=SURF, linewidth=1)
    a.bar(x, fb.values, 0.72, bottom=fo.values, color=PAID, label="Dari post yang di-boost", edgecolor=SURF, linewidth=1)
    a.set_title("Follow dari post per bulan", loc="left", fontsize=12, color=INK, fontweight="bold", pad=4)
    a.legend(loc="upper left", bbox_to_anchor=(0.30, 1.32), ncol=2, fontsize=11, handlelength=1, columnspacing=1.2)
    a.yaxis.set_major_locator(FixedLocator([0, 200, 400]))
    a = axs[2]; ygrid(a)
    a.bar(x, sp.values, 0.72, color=PAID, edgecolor=SURF, linewidth=1)
    a.set_title("Belanja iklan (Rp juta)", loc="left", fontsize=12, color=INK, fontweight="bold", pad=4)
    a.yaxis.set_major_locator(FixedLocator([0, 1, 2]))
    a.set_xticks(x); a.set_xticklabels([MON[p.month - 1] + ("\n" + str(p.year) if p.month in (1, 7) and p.year == 2025 or p.month == 1 else "")
                                         for p in months], fontsize=10.5)
    for lo, lab in [(-0.4, "S2 2025 · tanpa iklan"), (5.6, "S1 2026"), (11.6, "S2 2026")]:
        axs[0].text(lo, med.max() * 1.22, lab, fontsize=10.5, color=MUTED, va="top")
    save(fig, "c1_monthly")
    return med, fo, fb, sp

# ------------------------------------------------------------------ 2. Semester: organic vs boosted conversion (dot plot)
def semester():
    sem = lambda t: f"{'S1' if t.month <= 6 else 'S2'} {t.year}"
    d["sem"] = d.published.map(sem)
    order = ["S2 2025", "S1 2026", "S2 2026"]
    o = d[~d.boosted].groupby("sem").apply(lambda x: 1000 * x.follows.sum() / x.reach.sum()).reindex(order)
    b = d[d.boosted].groupby("sem").apply(lambda x: 1000 * x.follows.sum() / x.reach.sum()).reindex(order)
    fig, ax = plt.subplots(figsize=(6.4, 4.6)); ygrid(ax)
    x = np.arange(3)
    ax.plot(x, o.values, color=ORG, lw=2, marker="o", ms=9, mec=SURF, mew=2, label="Post organik")
    ax.plot(x[1:], b.values[1:], color=PAID, lw=2, marker="o", ms=9, mec=SURF, mew=2, label="Post yang di-boost")
    for i, v in enumerate(o.values): ax.annotate(de(v), (i, v), xytext=(0, 11), textcoords="offset points", ha="center", fontsize=13, fontweight="bold", color=INK)
    for i, v in list(enumerate(b.values))[1:]: ax.annotate(de(v), (i, v), xytext=(0, -20), textcoords="offset points", ha="center", fontsize=13, color=INK)
    ax.set_xticks(x); ax.set_xticklabels(order, fontsize=12); ax.set_xlim(-0.35, 2.35); ax.set_ylim(0, 8)
    ax.set_ylabel("Follow per 1.000 jangkauan"); ax.text(0, b.values[0] if not np.isnan(b.values[0]) else 0.6, "belum ada iklan", ha="center", fontsize=10.5, color=MUTED)
    ax.legend(loc="upper left", fontsize=11.5)
    save(fig, "c2_semester")
    return o, b

# ------------------------------------------------------------------ 3. Format: box plot (median, middle half) with every post as a dot
def formats():
    x = org[org.reach >= 300].copy(); cats = ["Reel", "Carousel", "Gambar"]
    rng = np.random.default_rng(3)
    fig, ax = plt.subplots(figsize=(4.7, 4.4)); xgrid(ax)
    for i, c in enumerate(cats):
        g = x[x.type == c]; v = g.fpk.clip(upper=35).values
        q1, med, q3 = np.percentile(g.fpk, [25, 50, 75])
        col = ORG if c == "Reel" else CTX
        ax.add_patch(plt.Rectangle((q1, i - 0.26), max(q3 - q1, 0.25), 0.52, facecolor=col, alpha=0.22, edgecolor=col, lw=1.2, zorder=2))
        ax.scatter(v, i + rng.uniform(-0.2, 0.2, len(v)), s=20, color=col, edgecolor=SURF, linewidth=0.6, zorder=3, alpha=0.9)
        ax.plot([med, med], [i - 0.3, i + 0.3], color=INK, lw=2.4, zorder=4, solid_capstyle="round")
        ax.text(med - 0.3, i - 0.33, f"median {de(med)}", ha="left", va="bottom", fontsize=11, fontweight="bold", color=INK)
        if c == "Gambar":
            o = g.loc[g.fpk.idxmax()]
            ax.annotate("1 post rekrutmen", (o.fpk, i + 0.08), xytext=(o.fpk + 3, i + 0.45), fontsize=10, color=MUTED,
                        arrowprops=dict(arrowstyle="-", color=MUTED, lw=0.8))
    ax.set_yticks(range(3)); ax.set_yticklabels([f"{FMT_ID[c]}\n{(x.type == c).sum()} post" for c in cats], fontsize=11.5)
    ax.invert_yaxis(); ax.set_xlim(-1, 36); ax.set_ylim(2.6, -0.5)
    ax.set_xlabel("Follow per 1.000 jangkauan (1 titik = 1 post)\nKotak = separuh post yang di tengah", fontsize=10.5)
    ax.spines["left"].set_visible(False)
    save(fig, "c3_format")

# ------------------------------------------------------------------ 4. Topic: share of feed vs follow rate (bubble)
def topics():
    """Each topic as dots (one per organic post) with its middle half as a box; right column: rate with and without the best post."""
    g = C.scorecard(d, "topic"); g = g[g.index.isin(TOPIC_ID) & ~g.index.isin(["Other / untagged", "Seasonal & greetings"])]
    g["share"] = 100 * g.posts / g.posts.sum()
    x = org.copy(); base = 1000 * x.follows.sum() / x.reach.sum()
    def rates(t):
        v = x[x.topic == t]; top = v.loc[v.follows.idxmax()]
        return 1000 * v.follows.sum() / v.reach.sum(), 1000 * (v.follows.sum() - top.follows) / (v.reach.sum() - top.reach)
    g["rate"], g["rate_wo_top"] = zip(*[rates(t) for t in g.index])
    g = g.sort_values("rate", ascending=False)
    strong_up = {"Parenting & child", "Work stress & burnout"}
    rng = np.random.default_rng(4)
    fig, ax = plt.subplots(figsize=(6.0, 4.85)); xgrid(ax)
    for i, (t, r) in enumerate(g.iterrows()):
        v = x[x.topic == t].fpk; col = ORG if t in strong_up else CTX
        q1, q3 = np.percentile(v, [25, 75])
        ax.add_patch(plt.Rectangle((q1, i - 0.3), max(q3 - q1, 0.2), 0.6, facecolor=col, alpha=0.22, edgecolor=col, lw=1, zorder=2))
        ax.scatter(v.clip(upper=35), i + rng.uniform(-0.22, 0.22, len(v)), s=13, color=col, edgecolor=SURF, linewidth=0.4, zorder=3)
        ax.text(37, i, de(r.rate), ha="center", va="center", fontsize=10.5, fontweight="bold", color=INK)
        ax.text(44, i, de(r.rate_wo_top), ha="center", va="center", fontsize=10.5, color=MUTED)
    ax.text(37, -0.95, "rata-rata", ha="center", fontsize=9, color=MUTED)
    ax.text(40.5, len(g) - 0.05, f"rata-rata akun {de(base)}", ha="center", va="center", fontsize=9.5, color=MUTED, style="italic")
    ax.text(44, -0.95, "tanpa post\nterbaik", ha="center", fontsize=9, color=MUTED, linespacing=0.95)
    ax.set_yticks(range(len(g))); ax.set_yticklabels([f"{TOPIC_ID[t]} ({int(r.posts)})" for t, r in g.iterrows()], fontsize=10.5)
    ax.set_ylim(len(g) + 0.2, -1.3); ax.set_xlim(-1, 47.5); ax.set_xticks([0, 10, 20, 30])
    ax.set_xlabel("Follow per 1.000 jangkauan (1 titik = 1 post organik)", fontsize=10.5)
    ax.spines["left"].set_visible(False)
    save(fig, "c4_topics")
    return g

# ------------------------------------------------------------------ 5. Model rate ratios with 95% CI (forest plot)
def forest():
    m = C.follow_model(d)
    rows = [("Format", "type: Reel", "Reels vs carousel"), ("Format", "type: Gambar", "Gambar vs carousel"),
            ("Topik", "topic: Parenting & child", "Anak & orang tua"), ("Topik", "topic: Work stress & burnout", "Burnout & stres kerja"),
            ("Topik", "topic: Career & study direction", "Karier & jurusan"), ("Topik", "topic: Psychologist & service intro", "Kenalan psikolog"),
            ("Topik", "topic: Love & relationships", "Cinta & hubungan"), ("Topik", "topic: Events & media", "Acara & media"),
            ("Caption", "job: Educate", "Mengajari"), ("Caption", "job: Ask / discuss", "Mengajak cerita"), ("Caption", "job: Sell / book", "Menjual"),
            ("Boost", "boosted[T.True]", "Di-boost vs organik")]
    rows = [r for r in rows if r[1] in m.index]
    fig, ax = plt.subplots(figsize=(6.3, 4.9)); xgrid(ax)
    ax.axvline(1, color=MUTED, lw=1)
    for i, (grp, k, lab) in enumerate(rows):
        r = m.loc[k]; sig = r.p < 0.05
        col = (ORG if r.rate_ratio > 1 else PAID) if sig else CTX
        ax.plot([r.lo, r.hi], [i, i], color=col, lw=2, solid_capstyle="round")
        ax.scatter(r.rate_ratio, i, s=70, color=col if sig else SURF, edgecolor=col, linewidth=2, zorder=3)
        ax.text(1.02, i, de(r.rate_ratio, 2) + "x", transform=ax.get_yaxis_transform(), va="center", ha="left", fontsize=11, color=INK, fontweight="bold" if sig else "normal")
    ax.set_xscale("log"); ax.set_xlim(0.08, 10); ax.xaxis.set_major_locator(FixedLocator([0.1, 0.25, 0.5, 1, 2, 4]))
    ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: de(v, 2 if v < 0.3 else (1 if v < 1 else 0)).rstrip(",") + "x"))
    ax.xaxis.set_minor_formatter(NullFormatter())
    ax.set_yticks(range(len(rows))); ax.set_yticklabels([r[2] for r in rows], fontsize=11); ax.invert_yaxis()
    ax.spines["left"].set_visible(False)
    ax.set_xlabel("Follow dibanding pembanding, pada jangkauan sama (log)")
    ax.scatter([], [], s=60, color=ORG, label="Signifikan (p < 0,05)"); ax.scatter([], [], s=60, color=SURF, edgecolor=CTX, linewidth=2, label="Belum signifikan")
    ax.legend(loc="lower left", bbox_to_anchor=(-0.02, 1.0), ncol=2, fontsize=10.5, handletextpad=0.2)
    save(fig, "c5_forest")

# ------------------------------------------------------------------ 6. Keywords: follows and chats (two lollipop panels, log)
def keywords():
    fam = C.keyword_drivers(d)
    words = C.keyword_drivers(d, words=["burnout", "cerita", "sesi", "komunitas", "kerja", "cemas"])
    k = pd.concat([fam, words], ignore_index=True)
    lab = {"Casual talk (nggak, udah, kadang, gimana)": "nggak, udah, kadang", "Burnout & work": "burnout, kerja, kantor, capek",
           "Career & study": "karier, jurusan, kuliah", "Specific emotions (cemas, overthinking, insecure)": "cemas, overthinking, insecure",
           "Invite to share (cerita yuk, komen, tulis)": "cerita yuk, komen, tulis", "Child & parent": "anak, ayah, versi kecil",
           "Service words (sesi, konseling, DM, link di bio)": "sesi, konseling, link di bio", "Psychologist face (M.Psi, kenalan, kak ...)": "M.Psi, kenalan, kak ...",
           "Event logistics (WIB, Sabtu, seat)": "WIB, Sabtu, seat", "Greetings & formal (terima kasih, selamat, Indonesia)": "terima kasih, selamat",
           "burnout": "“burnout”", "cerita": "“cerita”", "sesi": "“sesi”", "komunitas": "“komunitas”",
           "kerja": "“kerja”", "cemas": "“cemas”"}
    k["label"] = k.keyword.map(lab)
    fig, axs = plt.subplots(1, 2, figsize=(12.1, 4.75), gridspec_kw={"wspace": 0.08})
    for ax, val, p, title, col in [(axs[0], "vs_account", "p_follow", "Follow (vs rata-rata akun)", ORG),
                                   (axs[1], "chat_lift", "p_chat", "Chat dalam 3 hari (vs normal bulan itu)", PAID)]:
        z = k[[val, p, "label"]].copy(); z[val] = z[val].clip(lower=0.08)
        z = z.sort_values(val, ascending=False).reset_index(drop=True)
        xgrid(ax); ax.axvline(1, color=MUTED, lw=1)
        for i, r in z.iterrows():
            c = col if r[val] >= 1 else MUTED
            ax.plot([1, r[val]], [i, i], color=c, lw=1.6)
            fill = c if r[p] < 0.05 else (SURF if r[p] >= 0.1 else c)
            ax.scatter(r[val], i, s=64, color=fill, edgecolor=c, linewidth=2, zorder=3, alpha=1 if r[p] < 0.05 or r[p] >= 0.1 else 0.45)
            t = ("0x" if r[val] <= 0.081 else de(r[val], 2 if r[val] < 1 else 1) + "x")
            ax.text(r[val] * (1.13 if r[val] >= 1 else 0.88), i, t, va="center", ha="left" if r[val] >= 1 else "right",
                    fontsize=10.5, color=INK, fontweight="bold" if r[p] < 0.05 else "normal")
        ax.set_xscale("log"); ax.set_xlim(0.05, 6.5); ax.xaxis.set_major_locator(FixedLocator([0.1, 0.25, 0.5, 1, 2, 4]))
        ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: (de(v, 2) if v < 0.3 else de(v, 1) if v < 1 else f"{v:.0f}") + "x"))
        ax.xaxis.set_minor_formatter(NullFormatter())
        ax.set_yticks(range(len(z))); ax.set_yticklabels(z.label, fontsize=10.5); ax.invert_yaxis(); ax.spines["left"].set_visible(False)
        ax.set_title(title, loc="left", fontsize=12.5, fontweight="bold", color=INK)
    axs[1].scatter([], [], s=55, color=INK, label="p < 0,05"); axs[1].scatter([], [], s=55, color=INK, alpha=0.45, label="p < 0,10")
    axs[1].scatter([], [], s=55, color=SURF, edgecolor=INK, linewidth=2, label="belum signifikan")
    fig.legend(loc="outside lower center", ncol=3, fontsize=10.5, handletextpad=0.2)
    save(fig, "c6_keywords")

# ------------------------------------------------------------------ 7. Followers vs chats by topic (quadrant scatter)
def matrix(g):
    m = C.follow_model(d); x = C.chat_lift(d)
    lift = x.groupby("topic").apply(lambda z: z.obs.sum() / z.exp.sum())
    keep = ["Parenting & child", "Work stress & burnout", "Career & study direction", "Self-worth & emotions",
            "Psychologist & service intro", "Events & media", "Love & relationships"]
    fig, ax = plt.subplots(figsize=(6.2, 4.85))
    ax.axvline(1, color=MUTED, lw=1); ax.axhline(1, color=MUTED, lw=1)
    for t in sorted(keep, key=lambda k: -g.loc[k, "posts"]):   # big circles first, so small ones stay visible on top
        rr = 1.0 if t == "Self-worth & emotions" else m.loc[f"topic: {t}", "rate_ratio"]
        cl = lift.get(t, np.nan); n = g.loc[t, "posts"]
        col = ORG if rr > 1.5 else (PAID if cl > 1.5 else CTX)
        if t == "Parenting & child":   # rests on one post: 4,2x falls to 2,0x (p 0,16) without its best post -> hollow
            ax.scatter(rr, cl, s=60 + n * 6, facecolor=SURF, edgecolor=col, linewidth=2, zorder=3)
        else:
            ax.scatter(rr, cl, s=60 + n * 6, color=col, edgecolor=SURF, linewidth=2, zorder=3)
        ax.annotate(TOPIC_ID[t] + (" (masih diuji)" if t == "Parenting & child" else ""), (rr, cl), xytext={"Parenting & child": (8, 6), "Work stress & burnout": (6, -22), "Self-worth & emotions": (14, 10), "Career & study direction": (-14, -16), "Love & relationships": (0, 11)}.get(t, (10, -4)), ha="right" if t == "Career & study direction" else ("center" if t == "Love & relationships" else "left"),
                    textcoords="offset points", fontsize=11, color=INK)
    ax.set_xscale("log"); ax.set_yscale("log"); ax.set_xlim(0.2, 9); ax.set_ylim(0.25, 4)
    for a in (ax.xaxis, ax.yaxis):
        a.set_major_locator(FixedLocator([0.25, 0.5, 1, 2, 4])); a.set_minor_formatter(NullFormatter())
        a.set_major_formatter(FuncFormatter(lambda v, _: (de(v, 2) if v < 0.3 else de(v, 1) if v < 1 else f"{v:.0f}") + "x"))
    ax.set_xlabel("Follow vs harga diri & emosi (model)"); ax.set_ylabel("Chat dalam 3 hari vs normal")
    for (tx, ty, s, ha) in [(8.6, 3.6, "chat naik, follow naik", "right"), (0.21, 3.6, "chat naik, follow turun", "left"),
                            (8.6, 0.27, "follow naik, chat turun", "right"), (0.21, 0.27, "keduanya turun", "left")]:
        ax.text(tx, ty, s, ha=ha, va="top" if ty > 1 else "bottom", fontsize=10.5, color=MUTED, style="italic")
    save(fig, "c7_matrix")

# ------------------------------------------------------------------ 8. Boost: reach vs follows, every post
def boost():
    x = d[d.reach > 0].copy(); base = 1000 * org.follows.sum() / org.reach.sum() / 1000
    fig, ax = plt.subplots(figsize=(6.1, 4.85)); ygrid(ax); ax.xaxis.grid(True)
    rr = np.logspace(2, 5, 50); ax.plot(rr, rr * base, color=MUTED, lw=1)
    ax.text(70000, 70000 * base * 1.18, f"rata-rata organik\n{de(base*1000)} per 1.000", fontsize=10, color=MUTED, ha="right", va="bottom")
    o, b = x[~x.boosted], x[x.boosted]
    ax.scatter(o.reach, o.follows + 0.5, s=22, color=ORG, edgecolor=SURF, linewidth=0.8, alpha=0.85, label="Organik", zorder=3)
    ax.scatter(b.reach, b.follows + 0.5, s=40, color=PAID, edgecolor=SURF, linewidth=1.2, label="Di-boost", zorder=4)
    for cap, txt, xy in [("Siapa pun bisa tersenyum", "Reel boost: 102 follow", (900, 220)),
                         ("Di titik ini, pernah gak", "Carousel boost: 2 follow", (75000, 0.75)),
                         ("Data menunjukkan bahwa hingga 30%", "Boost terbesar: 54 follow", (75000, 4))]:
        r = x[x.caption.astype(str).str.startswith(cap)].iloc[0]
        ax.annotate(txt, (r.reach, r.follows + 0.5), xytext=xy, textcoords="data", ha="left" if xy[0] < 5000 else "right",
                    va="center", fontsize=10.5, color=INK, arrowprops=dict(arrowstyle="-", color=INK, lw=0.8, shrinkA=2, shrinkB=4))
    ax.set_xscale("log"); ax.set_yscale("log"); ax.set_xlim(150, 80000); ax.set_ylim(0.4, 300)
    ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v/1000:.0f}rb" if v >= 1000 else f"{v:.0f}"))
    ax.yaxis.set_major_locator(FixedLocator([0.5, 1.5, 10.5, 100.5])); ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v-0.5:.0f}"))
    ax.xaxis.set_minor_formatter(NullFormatter()); ax.yaxis.set_minor_formatter(NullFormatter())
    ax.set_xlabel("Jangkauan post (log)"); ax.set_ylabel("Follow dari post (log)")
    ax.legend(loc="upper left", bbox_to_anchor=(0, 0.88), fontsize=11, handletextpad=0.2)
    save(fig, "c8_boost")

# ------------------------------------------------------------------ 9. Cost per follow by quarter (two small multiples)
def cost():
    q = C.cost_per_follower(); q = q[q.index.astype(str).str.startswith("2026")]
    labs = [f"Q{p.quarter}" for p in q.index]
    fig, axs = plt.subplots(1, 2, figsize=(6.0, 2.1), gridspec_kw={"wspace": 0.1})
    a = axs[0]; ygrid(a)
    a.bar(labs, q.rp_per_boosted_follow / 1000, 0.6, color=PAID, edgecolor=SURF)
    for i, v in enumerate(q.rp_per_boosted_follow / 1000): a.text(i, v + 0.8, de(v) + "rb", ha="center", fontsize=10.5, color=INK)
    a.set_title("Rp per follow dari boost", loc="left", fontsize=11.5, fontweight="bold"); a.set_yticks([]); a.set_ylim(0, 30)
    a = axs[1]; ygrid(a)
    a.plot(labs, 100 * q.organic_share, color=ORG, lw=2, marker="o", ms=7, mec=SURF, mew=1.5)
    for i, v in enumerate(100 * q.organic_share): a.text(i, v + 8, f"{v:.0f}%", ha="center", fontsize=10.5, color=INK)
    a.set_title("Porsi follow dari organik", loc="left", fontsize=11.5, fontweight="bold"); a.set_yticks([]); a.set_ylim(0, 105)
    save(fig, "c9_cost")

# ------------------------------------------------------------------ 10. Chats by campaign: form filled vs not
def campaigns():
    c = C.campaign_leads().groupby(level=0).sum()
    ren = {"Psychologist face (ad)": "Iklan wajah psikolog", "Career/study test (ad)": "Iklan tes penjurusan", "Event": "Acara",
           "Organic post": "Post organik", "Seasonal": "Hari besar"}
    c = c.rename(index=ren).sort_values("leads", ascending=True)
    fig, ax = plt.subplots(figsize=(6.0, 2.55)); xgrid(ax)
    y = np.arange(len(c))
    ax.barh(y, c.forms, 0.62, color=ORG, edgecolor=SURF, label="Isi formulir")
    ax.barh(y, c.leads - c.forms, 0.62, left=c.forms, color=CTX, edgecolor=SURF, label="Hanya chat")
    for i, (l, f) in enumerate(zip(c.leads, c.forms)): ax.text(l + 0.8, i, f"{f} dari {l}", va="center", fontsize=10.5, color=INK)
    ax.set_yticks(y); ax.set_yticklabels(c.index, fontsize=11); ax.spines["left"].set_visible(False); ax.set_xticks([]); ax.set_xlim(0, 58)
    ax.legend(loc="lower right", fontsize=10.5, handlelength=1)
    save(fig, "c10_campaigns")

# ------------------------------------------------------------------ 11. B2C events and partnerships: follows and organic rate
CAMP_ID = {"Psikolog Teman Journey": "Psikolog Teman Journey", "Meaningful Journey stories": "Meaningful Journey",
           "Mamaya x Teman Journey": "Mamaya (Jan)", "Telering (LPDP package)": "Telering (LPDP)",
           "TemanVolunteer & internship": "TemanVolunteer & magang", "Career Reading": "Career Reading (Mar–Jul)",
           "Tes penjurusan & minat bakat": "Tes penjurusan & minat bakat", "Podcast Metro TV / Medcom": "Podcast Metro TV",
           "Halloween x lyfeat30s": "Halloween x lyfeat30s"}
def b2c_campaigns():
    g, base, dd = C.campaign_scorecard()
    g["reach"] = dd.groupby("campaign").reach.sum()
    g = g.sort_values("follows_per_1k_organic").rename(index=CAMP_ID)
    y = np.arange(len(g))
    fig, (a, b) = plt.subplots(1, 2, figsize=(7.7, 4.85), sharey=True, gridspec_kw={"width_ratios": [1.15, 1]})
    xgrid(a)
    a.barh(y, g.org_follows, 0.62, color=ORG, edgecolor=SURF, label="dari post organik")
    a.barh(y, g.follows - g.org_follows, 0.62, left=g.org_follows, color=PAID, edgecolor=SURF, label="dari post boost")
    for i, (f, r) in enumerate(zip(g.follows, g.reach)):
        a.text(f + 6, i, f"{f:.0f}  ·  {de(r / 1000)}rb jangk.", va="center", fontsize=9.5, color=INK)
    a.set_xlim(0, 470); a.set_xticks([0, 100, 200, 300]); a.tick_params(labelsize=9.5)
    a.set_title("Total follow (dan total jangkauan)", fontsize=11, color=INK, loc="left")
    a.legend(loc="lower right", fontsize=9.5, handlelength=1)
    a.set_yticks(y); a.set_yticklabels(g.index, fontsize=10.5); a.spines["left"].set_visible(False)
    xgrid(b)
    b.axvline(base, color=MUTED, lw=1, ls=(0, (3, 3)))
    b.text(base + 0.15, len(g) - 0.45, f"rata-rata akun {de(base)}", fontsize=9.5, color=MUTED, va="center")
    # Three tiers: above the account average (filled), worth considering at >= 1.5 per 1,000 (hollow terracotta),
    # below 1.5 (hollow grey). 1.5 is the team's own bar for "still worth considering".
    WORTH = 1.5
    b.axvspan(-0.3, WORTH, color="#F4F1EC", lw=0, zorder=0)
    b.axvline(WORTH, color=ORG, lw=1, ls=(0, (1, 2)))
    b.text(WORTH + 0.15, -0.75, "layak dipertimbangkan ≥ 1,5", fontsize=9.5, color=ORG, va="center",
           bbox=dict(boxstyle="square,pad=0.15", fc=SURF, ec="none"), zorder=4)
    v = g.follows_per_1k_organic
    b.hlines(y, 0, v, color=GRID, lw=2)
    b.scatter(v, y, s=60, color=np.where(v > base, ORG, SURF), edgecolor=np.where(v >= WORTH, ORG, MUTED), lw=1.5, zorder=3)
    for i, v in enumerate(g.follows_per_1k_organic): b.text(v + 0.3, i, de(v), va="center", fontsize=9.5, color=INK)
    b.set_xlim(-0.3, 9.5); b.set_ylim(-1.2, len(g) - 0.3); b.tick_params(labelsize=9.5)
    b.set_title("Follow per 1.000 jangkauan organik", fontsize=11, color=INK, loc="left")
    save(fig, "c11_b2c")

# ------------------------------------------------------------------ 12. Contributors: everyone named in captions, follows + ad chats
ROLE_ID = {"Psikolog TJ": "psikolog TJ", "Psikolog advisor": "advisor", "Psikolog": "psikolog", "Meaningful Journey": "Meaningful Journey",
           "Kolaborator": "kolaborator", "Tim / volunteer": "tim", "Tim": "tim", "Psikolog & tim": "psikolog & tim"}
def contributors():
    p = C.people_scorecard(); p = p[~p.role.str.startswith("Kreator")].copy()   # credited repost sources are not contributors
    p["score"] = p.follows + p.ad_chats_labelled
    p = p.sort_values(["score", "reach"], ascending=False).iloc[::-1]
    lab = [f"{n.replace(' (lyfeat30s)', '')}  ·  {ROLE_ID[r]}" for n, r in zip(p.index, p.role)]
    y = np.arange(len(p))
    fig, (a, b) = plt.subplots(1, 2, figsize=(12.1, 5.0), sharey=True, gridspec_kw={"width_ratios": [1, 1.5]})
    xgrid(a)
    a.barh(y, p.reach / 1000, 0.62, color=CTX, edgecolor=SURF)
    for i, v in enumerate(p.reach / 1000): a.text(v + 0.6, i, f"{de(v)}rb", va="center", fontsize=9, color=INK)
    a.set_xlim(0, 48); a.set_xticks([]); a.set_title("Jangkauan post yang menampilkan mereka", fontsize=11, color=INK, loc="left")
    a.set_yticks(y); a.set_yticklabels(lab, fontsize=9.5); a.spines["left"].set_visible(False)
    xgrid(b)
    b.barh(y, p.follows, 0.62, color=ORG, edgecolor=SURF, label="follow")
    b.barh(y, p.ad_chats_labelled, 0.62, left=p.follows, color=PAID, edgecolor=SURF, label="chat dari iklan bernama mereka")
    for i, (f, c) in enumerate(zip(p.follows, p.ad_chats_labelled)):
        t = f"{f:.0f} follow" + (f" + {c} chat" if c else "")
        b.text(f + c + 2, i, t, va="center", fontsize=9, color=INK)
    b.set_xlim(0, 200); b.set_xticks([]); b.set_title("Follow dan chat", fontsize=11, color=INK, loc="left")
    b.legend(loc="lower right", fontsize=9.5, handlelength=1)
    save(fig, "c12_people")

# ------------------------------------------------------------------ 13. Opening lines: follows and chats by type of first line
OPEN_ORDER = ["Pernyataan + perasaan", "Pertanyaan", "Pernyataan", "Pertanyaan + perasaan", "Salam / hari besar", "Pengumuman / event"]
OPEN_ID = {"Pernyataan + perasaan": "Kalimat biasa +\nkata perasaan", "Pertanyaan": "Kalimat tanya",
           "Pernyataan": "Kalimat biasa", "Pertanyaan + perasaan": "Kalimat tanya +\nkata perasaan",
           "Salam / hari besar": "Salam / hari besar", "Pengumuman / event": "Pengumuman / event"}
def openings():
    s, dd = C.opening_scorecard(); s = s.reindex([h for h in OPEN_ORDER if h in s.index]).iloc[::-1]
    oo = dd[~dd.boosted.astype(bool)]
    def loo(h):  # follows per 1k organic reach without the group's single best post
        x = oo[oo.opening == h].sort_values("follows").iloc[:-1]; return 1000 * x.follows.sum() / x.reach.sum()
    base = 1000 * org.follows.sum() / org.reach.sum()
    y = np.arange(len(s)); lab = [f"{OPEN_ID[h]}  ({n})" for h, n in zip(s.index, s.organic_posts)]
    fig, (a, b) = plt.subplots(1, 2, figsize=(7.7, 4.85), sharey=True, gridspec_kw={"width_ratios": [1.15, 1]})
    for ax, val, p, ref, col, ttl, lim, fmt in [
            (a, s.follows_per_1k, s.p_follow, base, ORG, "Follow per 1.000 jangkauan\norganik", (0, 11), lambda v: de(v)),
            (b, s.chat_lift, s.p_chat, 1.0, PAID, "Chat dalam 3 hari\n(1 = normal bulan itu)", (0, 2.4), lambda v: de(v, 2) + "x")]:
        xgrid(ax); ax.axvline(ref, color=MUTED, lw=1, ls="--")
        for i, (v, pp) in enumerate(zip(val, p)):
            c = col if v >= ref else MUTED
            ax.plot([ref, v], [i, i], color=c, lw=1.6)
            ax.scatter(v, i, s=70, color=c if pp < 0.1 else SURF, edgecolor=c, linewidth=2, zorder=3)
            xl = v if (v >= ref or ax is not a) else min(v, loo(val.index[i]))
            ax.text(xl + (lim[1] * 0.04 if v >= ref else -lim[1] * 0.04), i, fmt(v), va="center", ha="left" if v >= ref else "right",
                    fontsize=10, color=INK)
        ax.set_xlim(*lim); ax.set_xticks([]); ax.set_title(ttl, loc="left", fontsize=11, color=INK)
    for i, h in enumerate(s.index):  # grey tick: same group without its best post
        a.plot([loo(h)] * 2, [i - 0.22, i + 0.22], color=INK, lw=2, zorder=4)
    a.text(base + 0.15, len(s) - 0.35, f"rata-rata akun {de(base)}", fontsize=9, color=MUTED, ha="left")
    a.plot([6.2, 6.2], [-0.48, -0.22], color=INK, lw=2, clip_on=False)
    a.text(6.45, -0.35, "tanpa 1 post terbaik", fontsize=9, color=MUTED, va="center")
    a.set_yticks(y); a.set_yticklabels(lab, fontsize=9.5); a.spines["left"].set_visible(False); b.spines["left"].set_visible(False)
    a.set_ylim(-0.75, len(s) - 0.1)
    save(fig, "c13_openings")

# ------------------------------------------------------------------ 14. Content recipes: item combinations that go with top posts
RECIPES = {  # outcome -> [(items as written by content.post_items, Bahasa label)]
 "follow": [("kata: Bingung arah / jurusan", "Kata bingung arah / beda jurusan"),
            ("kata: Burnout & work + topik: Work stress & burnout", "Kata capek / burnout + topik stres kerja"),
            ("format: Reel + kata: Career & study", "Reels + kata karier / kuliah"),
            ("caption pendek + format: Reel + topik: Self-worth & emotions", "Reels + caption pendek + topik perasaan"),
            ("pembuka: Pengumuman / event", "Pembuka pengumuman / event"),
            ("format: Carousel + tugas: Sell / book", "Carousel yang menjual"),
            ("kata: Greetings & formal", "Kata seremonial (terima kasih, selamat)"),
            ("kata: Burnout & work + tugas: Sell / book", "Kata capek / burnout + caption menjual")],
 "chat":   [("caption panjang + kata: Career & study", "Caption panjang + kata karier / kuliah"),
            ("caption panjang + kata: Bingung arah / jurusan", "Caption panjang + kata bingung arah"),
            ("kata: Service words + pembuka: Pengumuman / event", "Kata layanan + pembuka pengumuman"),
            ("kata: Burnout & work + kata: Service words", "Kata capek / burnout + kata layanan"),
            ("kata: Burnout & work + topik: Self-worth & emotions", "Kata lelah / burnout + topik perasaan"),
            ("kata: Psychologist face + psikolog disebut", "Perkenalan psikolog"),
            ("akhir pekan + caption pendek + format: Carousel", "Carousel caption pendek, akhir pekan"),
            ("hari kerja + topik: Love & relationships", "Topik cinta, tayang hari kerja")],
}
def recipes():
    r = C.recipe_rules().set_index(["outcome", "items"])
    fig, axs = plt.subplots(1, 2, figsize=(12.1, 4.9), gridspec_kw={"wspace": 0.04})
    for ax, (oc, rows), col, ttl in [(axs[0], ("follow", RECIPES["follow"]), ORG, "Masuk 25% post organik dengan follow tertinggi"),
                                     (axs[1], ("chat", RECIPES["chat"]), PAID, "Chat 3 hari setelah tayang ≥ 1,5x normal")]:
        z = pd.DataFrame([dict(r.loc[(oc, k)], label=l) for k, l in rows])
        base = z.base.iat[0]; xgrid(ax)
        ax.axvline(base * 100, color=MUTED, lw=1, ls="--")
        ax.text(base * 100 + 2, -0.75, f"rata-rata {base * 100:.0f}%", fontsize=9, color=MUTED, ha="left")
        for i, q in z.iterrows():
            v = q.confidence * 100; c = col if v >= base * 100 else MUTED
            ax.plot([base * 100, v], [i, i], color=c, lw=1.6)
            ax.scatter(v, i, s=70, color=c if q.p < 0.05 else SURF, edgecolor=c, linewidth=2, zorder=3)
            ax.text(v + 5 if v >= base * 100 else base * 100 + 3, i, f"{q.hits:.0f} dari {q.posts:.0f} post", va="center",
                    ha="left", fontsize=9.5, color=INK)
        ax.axhline(3.5, color=GRID, lw=1)
        ax.set_xlim(-8, 118); ax.set_ylim(len(z) - 0.4, -1.1); ax.set_xticks([])
        ax.set_yticks(range(len(z))); ax.set_yticklabels(z.label, fontsize=10); ax.spines["left"].set_visible(False)
        ax.set_title(ttl, loc="left", fontsize=11.5, color=INK)
    axs[1].scatter([], [], s=55, color=INK, label="p < 0,05"); axs[1].scatter([], [], s=55, color=SURF, edgecolor=INK, linewidth=2, label="p ≥ 0,05")
    fig.legend(loc="outside lower center", ncol=2, fontsize=9.5, handletextpad=0.2)
    save(fig, "c14_recipes")

# ------------------------------------------------------------------ 15-17. Engagement (engagement.py)
import engagement as E
SHARE = "#8C7B6B"   # share line: a muted brown, direct-labelled, so identity never rests on colour alone
HALF_ID = {"2025H2": "S2 2025", "2026H1": "S1 2026", "2026H2": "S2 2026"}

def engagement_trend():
    """Left: share, save and follow per 1,000 organic reach by half-year (one unit, one axis).
    Right: post-level Spearman correlation of each engagement rate with the follow rate."""
    from scipy.stats import spearmanr
    dd = E.data(); o = E.organic(dd); halves = ["2025H2", "2026H1", "2026H2"]
    r = {k: [1000 * o[o.half == h][k].sum() / o[o.half == h].reach.sum() for h in halves] for k in ("shares", "saves", "follows")}
    x = o[o.reach >= 200]
    rho = {k: spearmanr(x[k] / x.reach, x.follows / x.reach) for k in ("likes", "comments", "shares", "saves")}
    fig, (a, b) = plt.subplots(1, 2, figsize=(6.1, 4.85), gridspec_kw={"width_ratios": [1.25, 1]})
    ygrid(a); xs = np.arange(3)
    for k, col, lab in [("shares", SHARE, "Share"), ("saves", PAID, "Save"), ("follows", ORG, "Follow")]:
        a.plot(xs, r[k], color=col, lw=2.2, marker="o", ms=7)
        dy = {"shares": 0.6, "saves": 0.6, "follows": -1.1}[k]   # start value; end value sits in the series label
        a.text(0, r[k][0] + dy, de(r[k][0]), ha="center", fontsize=9.5, color=INK)
        a.text(2.12, r[k][2], f"{lab} {de(r[k][2])}", va="center", fontsize=10.5, color=col, fontweight="bold")
    a.set_xticks(xs); a.set_xticklabels([HALF_ID[h] for h in halves], fontsize=10); a.set_xlim(-0.3, 3.0); a.set_ylim(0, 15)
    a.set_yticks([0, 5, 10, 15]); a.set_title("Per 1.000 jangkauan organik", loc="left", fontsize=11)
    names = {"likes": "Like", "comments": "Komentar", "shares": "Share", "saves": "Save"}
    keys = list(names); vals = [rho[k].statistic for k in keys]; ps = [rho[k].pvalue for k in keys]
    xgrid(b); b.axvline(0, color=MUTED, lw=1)
    for i, (k, v, pp) in enumerate(zip(keys, vals, ps)):
        col = PAID if (k == "saves") else (SHARE if k == "shares" else CTX)
        b.barh(i, v, color=col, height=0.55)
        b.text(v + (0.02 if v >= 0 else -0.02), i, ("+" if v >= 0 else "") + de(v, 2) + ("" if pp < 0.1 else "  (acak)"),
               va="center", ha="left" if v >= 0 else "right", fontsize=9.5, color=INK)
    b.set_yticks(range(4)); b.set_yticklabels([names[k] for k in keys], fontsize=10); b.invert_yaxis()
    b.set_xlim(-0.45, 0.6); b.set_xticks([]); b.spines["left"].set_visible(False)
    b.set_title("Sejalan dengan follow?\n(korelasi per post)", loc="left", fontsize=11)
    save(fig, "c15_engagement")

TRI_ROWS = [("Format", "type", ["Reel", "Carousel", "Gambar"], {"Reel": "Reels", "Carousel": "Carousel", "Gambar": "Gambar tunggal"}),
            ("Topik", "topic_m", ["Work stress & burnout", "Parenting & child", "Career & study direction", "Self-worth & emotions",
                                  "Love & relationships", "Psychologist & service intro", "Events & media"], None),
            ("Pembuka", "opening", ["Pernyataan + perasaan", "Pernyataan", "Pertanyaan", "Pengumuman / event"],
             {"Pernyataan + perasaan": "Kalimat biasa + kata perasaan", "Pernyataan": "Kalimat biasa", "Pertanyaan": "Kalimat tanya",
              "Pengumuman / event": "Pengumuman di depan"})]

def trifecta():
    """Heatmap: share, save, follow (organic, per 1k reach) and IG chat lift, each as an index vs the account (1 = average).
    Diverging: terracotta above average, blue below, neutral at 1. Log scale so 0.5x and 2x sit equally far from 1."""
    from matplotlib.colors import LinearSegmentedColormap
    dd = E.data(); rows, labels, groups = [], [], []
    for g, col, keep, ren in TRI_ROWS:
        t, _ = E.trifecta(dd, col)
        for k in keep:
            rows.append(t.loc[k, ["share_idx", "save_idx", "follow_idx", "chat_lift"]].values.astype(float))
            labels.append((ren or TOPIC_ID).get(k, k) + f"  ({int(t.loc[k, 'posts'])})"); groups.append(g)
    M = np.array(rows); L = np.log2(np.clip(M, 0.25, 4))
    cmap = LinearSegmentedColormap.from_list("div", ["#2F4A8A", "#9FB0D6", "#F3EFE9", "#E4A886", "#8A3008"])
    fig, ax = plt.subplots(figsize=(7.7, 4.85))
    ax.imshow(L, cmap=cmap, vmin=-2, vmax=2, aspect="auto")
    for i in range(M.shape[0]):
        for j in range(M.shape[1]):
            v = M[i, j]; ax.text(j, i, de(v, 1) + "x", ha="center", va="center", fontsize=9.5,
                                 color="white" if abs(L[i, j]) > 1.1 else INK, fontweight="bold" if v >= 1 else "normal")
    ax.set_xticks(range(4)); ax.set_xticklabels(["Share", "Save", "Follow", "Chat"], fontsize=10.5); ax.xaxis.tick_top()
    ax.set_yticks(range(len(labels))); ax.set_yticklabels(labels, fontsize=9.5)
    for sp in ax.spines.values(): sp.set_visible(False)
    edges = [i for i in range(1, len(groups)) if groups[i] != groups[i - 1]]
    for e in edges: ax.axhline(e - 0.5, color="white", lw=4)
    ax.tick_params(length=0)
    save(fig, "c16_trifecta")

def ml_engagement():
    """Out-of-fold deviance explained (D2) of a gradient boosted model per outcome; below 0 = worse than the account average."""
    dd = E.data(); o = E.organic(dd)
    names = [("shares", "Share"), ("saves", "Save"), ("likes", "Like"), ("comments", "Komentar"), ("follows", "Follow")]
    res = {k: E.ml(o, k, reps=6) for k, _ in names}
    fig, (a, b) = plt.subplots(1, 2, figsize=(6.1, 4.85), gridspec_kw={"width_ratios": [1.1, 1]})
    xgrid(a); a.axvline(0, color=MUTED, lw=1)
    for i, (k, lab) in enumerate(names):
        v = res[k][0]; col = ORG if v > 0.05 else CTX
        a.barh(i, v, color=col, height=0.55)
        a.text(v + (0.015 if v >= 0 else -0.015), i, f"{v * 100:+.0f}%".replace("+-", "-"), va="center", ha="left" if v >= 0 else "right", fontsize=10)
    a.set_yticks(range(5)); a.set_yticklabels([l for _, l in names], fontsize=10.5); a.invert_yaxis()
    a.set_xlim(-0.42, 0.42); a.set_xticks([]); a.spines["left"].set_visible(False)
    a.set_title("Seberapa bisa ditebak?\n(uji silang, 0 = rata-rata akun)", loc="left", fontsize=11)
    imp = res["shares"][1].clip(lower=0); ren = {"half": "Waktu (semester)", "type": "Format", "job": "Tugas caption", "topic": "Topik", "opening": "Pembuka"}
    imp = imp / imp.sum()
    xgrid(b)
    for i, (k, v) in enumerate(imp.items()):
        b.barh(i, v, color=ORG if i < 2 else CTX, height=0.55); b.text(v + 0.02, i, f"{v * 100:.0f}%", va="center", fontsize=10)
    b.set_yticks(range(len(imp))); b.set_yticklabels([ren[k] for k in imp.index], fontsize=10); b.invert_yaxis()
    b.set_xlim(0, 1.0); b.set_xticks([]); b.spines["left"].set_visible(False)
    b.set_title("Penentu share\n(bagian dari daya tebak)", loc="left", fontsize=11)
    save(fig, "c17_ml_engagement")
    return res

# ------------------------------------------------------------------ 18. Chat lift with ad spend held equal (chat_model.py)
import chat_model as CM
CHAT_ROWS = [("tugas: Sell / book", "Caption menjual / ajak booking"), ("kata: Service words (sesi, konseling, DM, link di bio)", "Kata layanan (sesi, konseling)"),
             ("topik: Self-worth & emotions", "Topik harga diri & emosi"), ("kata tunggal: cemas", "Kata “cemas”"), ("kata tunggal: cerita", "Kata “cerita”"),
             ("format: Carousel", "Carousel"), ("pembuka: Pengumuman / event", "Pembuka pengumuman"), ("topik: Career & study direction", "Topik karier & jurusan"),
             ("format: Reel", "Reels"), ("stories hari itu", "Hari dengan stories"), ("kata tunggal: burnout", "Kata “burnout”"),
             ("pembuka: Salam / hari besar", "Pembuka salam / hari besar"), ("topik: Love & relationships", "Topik cinta & hubungan")]

def chat_adjusted():
    t, _ = CM.run(); t = t.reindex([k for k, _ in CHAT_ROWS]); lab = dict(CHAT_ROWS)
    fig, ax = plt.subplots(figsize=(7.7, 4.85)); xgrid(ax); ax.axvline(1, color=MUTED, lw=1)
    for i, (k, r) in enumerate(t.iterrows()):
        c = PAID if r.chat_rr_ads_held >= 1 else MUTED
        ax.plot([r.lo, r.hi], [i, i], color=c, lw=1.4, alpha=0.6)
        ax.scatter(r.chat_rr_ads_held, i, s=70, color=c if r.p < 0.05 else SURF, edgecolor=c, linewidth=2, zorder=3)
        ax.text(max(min(r.hi, 9), 1.0) * 1.08, i, de(r.chat_rr_ads_held, 1) + "x" + (f"   q {de(r.q_bh, 2)}" if r.p < 0.05 else ""),
                va="center", fontsize=9.5, color=INK)
    ax.set_xscale("log"); ax.set_xlim(0.08, 30)
    ax.xaxis.set_major_locator(FixedLocator([0.1, 0.25, 0.5, 1, 2, 4, 8])); ax.xaxis.set_minor_formatter(NullFormatter())
    ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: (de(v, 2) if v < 0.3 else de(v, 1) if v < 1 else f"{v:.0f}") + "x"))
    ax.set_yticks(range(len(t))); ax.set_yticklabels([f"{lab[k]}  ({int(n)})" for k, n in zip(t.index, t.posts_2026)], fontsize=10)
    ax.invert_yaxis(); ax.spines["left"].set_visible(False)
    ax.set_title("Chat dalam 3 hari setelah post, iklan disamakan (1 = hari biasa)", loc="left", fontsize=11)
    save(fig, "c18_chat_adjusted")
    return t

# ------------------------------------------------------------------ 19. Seasonality: kept followers, IG chats, ad spend by month
def season():
    s = spend(); s = s[~s.topup]; L = C.leads(); ig = L[L.source.eq("Instagram")]; j = C.join_months()
    months = pd.period_range("2025-07", "2026-11", freq="M")
    kept = j.set_index(pd.PeriodIndex(j.join_month, freq="M")).current_followers_who_joined.reindex(months).fillna(0)
    dm = pd.read_csv(OUT / "dm_monthly.csv", index_col=0); dm.index = pd.PeriodIndex(dm.index, freq="M")   # dm_funnel.py
    chats = dm.combined_hi.reindex(months).fillna(0)
    sp = s.groupby(s.date.dt.to_period("M")).amount.sum().reindex(months).fillna(0) / 1e6
    x = np.arange(len(months))
    fig, axs = plt.subplots(3, 1, figsize=(7.7, 4.85), sharex=True, gridspec_kw={"hspace": 0.15})
    rows = [(kept, ORG, "Follower yang bertahan, per bulan bergabung", lambda v: f"{v:.0f}"),
            (chats, PAID, "Chat calon klien: DM + rekap leads, tanpa data ganda (data mulai Jan 2026)", lambda v: f"{v:.0f}"),
            (sp, CTX, "Belanja iklan (Rp juta)", lambda v: de(v, 1))]
    q0 = [i for i, m in enumerate(months) if m.month in (1, 7)]
    for ax, (v, col, ttl, fmt) in zip(axs, rows):
        for k, (a, b) in enumerate([(0, 6), (6, 9), (9, 12), (12, 15), (15, 17)]):
            if k % 2: ax.axvspan(a - 0.5, b - 0.5, color="#F4F0EA", zorder=0, lw=0)
        ax.bar(x, v.values, color=col, width=0.7, zorder=2)
        top = v.max(); ax.set_ylim(0, top * 1.45); ax.set_yticks([]); ax.spines["left"].set_visible(False)
        for i, val in enumerate(v.values):
            if val > 0: ax.text(i, val + top * 0.04, fmt(val), ha="center", fontsize=8, color=INK)
        ax.set_title(ttl, loc="left", fontsize=10, color=INK, pad=2)
    axs[0].plot([7.1, 8.1], [kept.max() * 1.27] * 2, color=MUTED, lw=1.2)   # Ramadan 2026: about 18 Feb to 19 Mar
    axs[0].text(7.6, kept.max() * 1.3, "Ramadan", ha="center", va="bottom", fontsize=8.5, color=MUTED)
    for a, b, lab in [(0, 6, "S2 2025"), (6, 9, "Q1 2026"), (9, 12, "Q2"), (12, 15, "Q3"), (15, 17, "Q4")]:
        axs[2].text((a + b - 1) / 2, -sp.max() * 0.62, lab, ha="center", fontsize=9.5, color=INK, fontweight="bold")
    axs[2].set_xticks(x); axs[2].set_xticklabels([MON[m.month - 1] for m in months], fontsize=8.5)
    save(fig, "c19_season")

if __name__ == "__main__":
    monthly(); chat_adjusted(); season(); engagement_trend(); trifecta(); ml_engagement(); semester(); formats(); g = topics(); forest(); keywords(); matrix(g); boost(); cost(); campaigns(); b2c_campaigns(); contributors(); openings(); recipes()
