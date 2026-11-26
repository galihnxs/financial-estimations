"""Charts for the 2027 forecast slides (Bahasa labels). Reads ../deck/forecast_2027.json.
Run: python -I -W ignore forecast_charts.py  ->  ../deck/charts/c20_*.png .. c22_*.png
Palette as deck_charts.py: ORG = plan A (recommended), PAID = ad money / plan B, CTX = context. One axis per panel."""
import json, pathlib
import numpy as np
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter

ROOT = pathlib.Path(__file__).resolve().parents[1]
J = json.loads((ROOT / "deck" / "forecast_2027.json").read_text())
OUT = ROOT / "deck" / "charts"
ORG, PAID, CTX, ORG_L = "#9B3809", "#4A64A8", "#C9C2B8", "#E2B49B"
INK, MUTED, GRID, SURF = "#2B1A14", "#6B5A50", "#E9E4DD", "#FFFFFF"
plt.rcParams.update({"font.family": "Helvetica Neue", "font.size": 12, "axes.edgecolor": GRID, "axes.linewidth": 0.8,
                     "axes.labelcolor": MUTED, "xtick.color": MUTED, "ytick.color": MUTED, "text.color": INK,
                     "axes.spines.top": False, "axes.spines.right": False, "xtick.major.size": 0, "ytick.major.size": 0,
                     "grid.color": GRID, "grid.linewidth": 0.8, "legend.frameon": False,
                     "figure.facecolor": SURF, "figure.constrained_layout.use": True, "axes.facecolor": SURF, "savefig.facecolor": SURF})
MON = J["months"]; x = np.arange(12)
th = lambda v: f"{v:,.0f}".replace(",", ".")
def save(fig, name): fig.savefig(OUT / f"{name}.png", dpi=220); plt.close(fig); print("saved", name)
def ygrid(ax): ax.yaxis.grid(True); ax.set_axisbelow(True); ax.spines["left"].set_visible(False)
def shade(ax):
    ax.axvspan(-0.5, 2.5, color="#F7F2EA", zorder=0, lw=0)
    ax.axvline(2.5, color=MUTED, lw=1, ls=(0, (3, 3)), zorder=1)
    ax.axvline(5.5, color=MUTED, lw=1, ls=(0, (3, 3)), zorder=1)

# ------------------------------------------------------------------ c20: forecast, three panels
def forecast():
    A, B = J["result"]["A"], J["result"]["B"]
    fig, axs = plt.subplots(1, 3, figsize=(12.1, 4.3))
    panels = [("cum_followers", "Total follower akhir bulan", th), ("chats", "Chat calon klien per bulan", th), ("clients", "Klien konseling berbayar per bulan", th)]
    for ax, (k, t, fmt) in zip(axs, panels):
        ygrid(ax); shade(ax)
        for s, col, lab in [("B", PAID, "B: gerbang gagal"), ("A", ORG, "A: gerbang lolos")]:
            r = J["result"][s][k]
            ax.fill_between(x, r["p10"], r["p90"], color=col, alpha=0.13, lw=0, zorder=2)
            ax.plot(x, r["p50"], color=col, lw=2, zorder=3, label=lab)
            ax.annotate(fmt(r["p50"][-1]), (11, r["p50"][-1]), xytext=(4, 0), textcoords="offset points", va="center", fontsize=11,
                        color=INK, fontweight="bold" if s == "A" else "normal")
        ax.set_title(t, loc="left", fontsize=12.5, fontweight="bold", color=INK, pad=6)
        ax.set_xticks([0, 3, 6, 9, 11]); ax.set_xticklabels([MON[i] for i in [0, 3, 6, 9, 11]])
        ax.set_xlim(-0.5, 12.6); ax.set_ylim(0 if k != "cum_followers" else 3500, None)
        ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: th(v)))
    axs[1].text(1, axs[1].get_ylim()[1] * 0.985, "Q1: perbaiki alur", ha="center", va="top", fontsize=10, color=MUTED)
    axs[0].legend(loc="upper left", bbox_to_anchor=(0.0, 0.9), fontsize=10.5, handlelength=1.2)
    save(fig, "c20_forecast")

# ------------------------------------------------------------------ c21: format mix and ad budget per month
def formats():
    P = J["plan"]; f = P["formats"]
    fig, axs = plt.subplots(1, 2, figsize=(12.1, 4.0), gridspec_kw={"width_ratios": [1.05, 1]})
    ax = axs[0]; ygrid(ax)
    bottom = np.zeros(12)
    for k, col, lab in [("Reel", ORG, "Reels"), ("Carousel", ORG_L, "Carousel"), ("Gambar", CTX, "Gambar tunggal")]:
        v = np.array(f[k]); ax.bar(x, v, 0.72, bottom=bottom, color=col, edgecolor=SURF, linewidth=1, label=lab)
        for i in [0, 6]:
            ax.text(i, bottom[i] + v[i] / 2, f"{v[i]}", ha="center", va="center", fontsize=10, color=SURF if k == "Reel" else INK)
        bottom += v
    ax.set_xticks(x); ax.set_xticklabels([m[:3] for m in MON], fontsize=10)
    ax.set_title("Post feed per bulan menurut format", loc="left", fontsize=12.5, fontweight="bold", pad=6)
    ax.legend(loc="upper left", bbox_to_anchor=(0, 1.0), ncol=3, fontsize=10.5, handlelength=1); ax.set_ylim(0, 25)
    ax = axs[1]; ygrid(ax)
    bud = np.array(P["budget"]["A"]) / 1e6; cs = np.array(P["chat_share"])
    ax.bar(x, bud * cs, 0.72, color=PAID, edgecolor=SURF, linewidth=1, label="Iklan chat")
    ax.bar(x, bud * (1 - cs), 0.72, bottom=bud * cs, color="#9FB0D6", edgecolor=SURF, linewidth=1, label="Boost reel pemenang")
    bb = np.array(P["budget"]["B"]) / 1e6
    ax.step(np.r_[x - 0.5, 11.5], np.r_[bb, bb[-1]], where="post", color=INK, lw=1.3, ls=(0, (2, 2)), label="Batas bila gerbang gagal")
    for i in [0, 3, 6]: ax.text(i, bud[i] + 0.07, f"{bud[i]:.1f}".replace(".", ","), ha="center", fontsize=10.5, color=INK)
    ax.set_xticks(x); ax.set_xticklabels([m[:3] for m in MON], fontsize=10); ax.set_ylim(0, 3.2)
    ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"Rp{v:.1f} jt".replace(".", ",") if v else "0"))
    ax.set_title("Anggaran iklan per bulan, rencana A (Rp juta)", loc="left", fontsize=12.5, fontweight="bold", pad=6)
    ax.legend(loc="upper left", fontsize=10.5, handlelength=1.2)
    save(fig, "c21_format_budget")

# ------------------------------------------------------------------ c22: topic mix
TOPIC_ID = {"Parenting & child": "Anak & orang tua", "Work stress & burnout": "Burnout & stres kerja",
            "Career & study direction": "Karier & jurusan", "Self-worth & emotions": "Harga diri & emosi",
            "Psychologist & service intro": "Kenalan psikolog & layanan", "Events & media": "Acara & media",
            "Love & relationships": "Cinta & hubungan", "B2B & institutions": "B2B & institusi", "Hiring & volunteer": "Rekrutmen"}
def topics():
    mix = J["topic_mix"]; rr = {t["topic"]: t for t in J["topics"]}
    order = sorted(mix, key=lambda t: -mix[t])
    fixed = {"B2B & institutions", "Psychologist & service intro", "Events & media", "Hiring & volunteer"}
    fig, ax = plt.subplots(figsize=(7.3, 4.6))
    y = np.arange(len(order))
    ax.barh(y, [mix[t] * 100 for t in order], 0.66, color=[CTX if t in fixed else ORG for t in order], edgecolor=SURF)
    for i, t in enumerate(order):
        per_y = mix[t] * J["plan"]["posts"] * 12
        ax.text(mix[t] * 100 + 0.6, i, f"{mix[t]*100:.0f}%  ·  ±{per_y:.0f} post setahun", va="center", fontsize=10.5, color=INK)
    ax.set_yticks(y); ax.set_yticklabels([TOPIC_ID[t] for t in order], fontsize=11); ax.invert_yaxis()
    ax.set_xlim(0, 36); ax.xaxis.set_visible(False); ax.spines["bottom"].set_visible(False); ax.spines["left"].set_color(GRID)
    ax.set_title("Porsi post feed sepanjang 2027", loc="left", fontsize=12.5, fontweight="bold", pad=6)
    from matplotlib.patches import Patch
    ax.legend(handles=[Patch(color=ORG, label="Untuk follower (porsi dari model)"), Patch(color=CTX, label="Tugas tetap (chat, B2B, rekrutmen)")],
              loc="lower right", fontsize=10, handlelength=1)
    save(fig, "c22_topic_mix")

if __name__ == "__main__":
    forecast(); formats(); topics()
