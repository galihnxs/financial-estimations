"""Deck A visuals, v3 (Phase 2): rebuild every off-system page of the master proposal
on the v2 navy system, and add the benchmark pages (Ringkasan, Pemetaan Talenta,
Contoh Luaran, Pilihan alat ukur, Pilot, Ketentuan).

Same approach as v2: each slide = one PNG design layer + photos placed in Canva as
separate, replaceable images at the slot geometry written to deck_visuals_v3/slots.json.
The logo stays a Canva element. Prices are masked as "Rp •••".

Run:  /opt/homebrew/bin/python3 -I deck_visuals_v3.py [key ...]
"""
import json
import math
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "..", "deck_visuals_v3")
SRC = os.path.join(OUT, "html")
os.makedirs(SRC, exist_ok=True)

# Reuse the v2 design system (CSS, icons, squiggle, polaroid, page shell).
_v2 = open(os.path.join(HERE, "deck_visuals_v2.py")).read().split("HTML = {}")[0]
_ns = {"__file__": os.path.join(HERE, "deck_visuals_v2.py")}
exec(_v2, _ns)
NAVY, MID, LIGHT, SAND, SAND2, CREAM, INK = (_ns[k] for k in ("NAVY", "MID", "LIGHT", "SAND", "SAND2", "CREAM", "INK"))
CSS, ICON, CHROME = _ns["CSS"], _ns["ICON"], _ns["CHROME"]
icon, squiggle, base_deco = _ns["icon"], _ns["squiggle"], _ns["base_deco"]
SLOTS = _ns["SLOTS"]
ICON.update({
    "clock": '<circle cx="32" cy="32" r="22"/><path d="M32 18v15l10 6"/>',
    "lock": '<rect x="14" y="28" width="36" height="26" rx="5"/><path d="M22 28v-8a10 10 0 0 1 20 0v8"/>',
    "map": '<path d="M8 16l16-6 16 6 16-6v38l-16 6-16-6-16 6z"/><path d="M24 10v38M40 16v38"/>',
    "grid": '<rect x="10" y="10" width="12" height="12" rx="2"/><rect x="26" y="10" width="12" height="12" rx="2"/><rect x="42" y="10" width="12" height="12" rx="2"/><rect x="10" y="26" width="12" height="12" rx="2"/><rect x="26" y="26" width="12" height="12" rx="2"/><rect x="42" y="26" width="12" height="12" rx="2"/><rect x="10" y="42" width="12" height="12" rx="2"/><rect x="26" y="42" width="12" height="12" rx="2"/><rect x="42" y="42" width="12" height="12" rx="2"/>',
    "doc": '<path d="M16 8h22l12 12v36H16z"/><path d="M38 8v12h12M24 32h18M24 40h18M24 48h10"/>',
    "chat": '<path d="M10 14h44v28H30l-12 10V42h-8z"/>',
    "pin": '<path d="M32 56s-16-16-16-28a16 16 0 0 1 32 0c0 12-16 28-16 28z"/><circle cx="32" cy="28" r="6"/>',
    "card": '<rect x="8" y="16" width="48" height="32" rx="5"/><path d="M8 26h48M16 40h10"/>',
    "cal": '<rect x="10" y="14" width="44" height="40" rx="5"/><path d="M10 26h44M22 8v12M42 8v12"/>',
    "star": '<path d="M32 8l7 15 16 2-12 11 3 16-14-8-14 8 3-16-12-11 16-2z"/>',
    "child": '<circle cx="32" cy="16" r="7"/><path d="M20 30h24M32 26v14M32 40l-9 14M32 40l9 14"/>',
    "phone": '<path d="M20 8h24v48H20z"/><path d="M28 48h8"/>',
    "art": '<path d="M32 8a24 24 0 1 0 0 48c4 0 5-3 3-6s0-7 4-7h6a11 11 0 0 0 11-11C56 18 45 8 32 8z"/><circle cx="20" cy="30" r="3"/><circle cx="28" cy="19" r="3"/><circle cx="41" cy="20" r="3"/>',
})

EXTRA = f"""
.lead{{font-size:26px;line-height:1.5;font-weight:300}}
.lab{{font-size:16px;letter-spacing:2px;text-transform:uppercase;font-weight:600}}
.pill{{display:inline-block;padding:10px 22px;border-radius:999px;font-weight:600;font-size:20px;white-space:nowrap}}
.badge{{position:absolute;padding:10px 24px;border-radius:999px;background:{SAND2};color:{NAVY};font-weight:700;font-size:20px;
  box-shadow:0 10px 24px rgba(0,0,0,.25)}}
table.t{{border-collapse:separate;border-spacing:0;width:100%;color:{INK}}}
table.t th{{background:{NAVY};color:{SAND2};font-size:17px;letter-spacing:1.6px;text-transform:uppercase;text-align:left;padding:16px 20px;font-weight:600}}
table.t td{{background:{CREAM};font-size:21px;line-height:1.38;padding:14px 20px;border-top:2px solid rgba(16,74,112,.10);vertical-align:top}}
table.t tr:nth-child(even) td{{background:#f7efdc}}
table.t th:first-child{{border-top-left-radius:20px}} table.t th:last-child{{border-top-right-radius:20px}}
table.t tr:last-child td:first-child{{border-bottom-left-radius:20px}} table.t tr:last-child td:last-child{{border-bottom-right-radius:20px}}
"""


def page(body):
    return (f'<!doctype html><html><head><meta charset="utf-8"><style>{CSS}{EXTRA}</style></head>'
            f'<body>{base_deco()}{body}</body></html>')


def polaroid(key, media, fx, fy, fw, fh, rot, pad=18, bottom=70, tape=True, caption=""):
    pw, ph = fw - 2 * pad, fh - pad - bottom
    ox, oy = 0, (pad + ph / 2) - fh / 2
    a = math.radians(rot)
    cx, cy = fx + fw / 2, fy + fh / 2
    pcx = cx + ox * math.cos(a) - oy * math.sin(a)
    pcy = cy + ox * math.sin(a) + oy * math.cos(a)
    SLOTS.setdefault(key, []).append({"media": media, "left": round(pcx - pw / 2, 2), "top": round(pcy - ph / 2, 2),
                                      "width": pw, "height": ph, "rotation": rot})
    t = (f'<div class="abs" style="left:{fw/2-70}px;top:-30px;width:140px;height:44px;background:rgba(246,227,182,.9);transform:rotate(-4deg)"></div>'
         if tape else "")
    cap = (f'<div class="abs" style="left:20px;right:20px;bottom:14px;text-align:center;color:{NAVY};font-weight:600;font-size:21px;line-height:1.25">{caption}</div>'
           if caption else "")
    return (f'<div class="abs" style="left:{fx}px;top:{fy}px;width:{fw}px;height:{fh}px;transform:rotate({rot}deg);background:#fff;'
            f'box-shadow:0 30px 60px rgba(4,24,40,.38)"><div class="slot" style="left:{pad}px;top:{pad}px;width:{pw}px;height:{ph}px"></div>{t}{cap}</div>')


def slot(key, media, x, y, w, h):
    SLOTS.setdefault(key, []).append({"media": media, "left": x, "top": y, "width": w, "height": h, "rotation": 0})
    return f'<div class="slot" style="left:{x}px;top:{y}px;width:{w}px;height:{h}px"></div>'


def head(tag, title, size=76, top_tag=160, width=1700, sub=None, sub_w=1100):
    s = (f'<div class="tag" style="top:{top_tag}px">{tag}</div>'
         f'<div class="abs h" style="left:108px;top:{top_tag+102}px;font-size:{size}px;width:{width}px;letter-spacing:-{size/36:.1f}px">{title}</div>')
    if sub:
        s += f'<div class="abs lead" style="left:108px;top:{top_tag+112+size*1.05:.0f}px;width:{sub_w}px">{sub}</div>'
    return s


def chk(dark=False):
    return icon("check", 36, SAND2 if dark else NAVY)


def dash(dark=False):
    return f'<span style="font-size:26px;opacity:.35;font-weight:700">&ndash;</span>'


HTML = {}

# ---------------------------------------------------------------- Ringkasan (B1) on p1
R = [("map", "Pemetaan talenta", "Psikolog PIO menyusun peta talenta, talent box, dan rekomendasi untuk setiap peserta dari hasil tes dan data kinerja.",
      "Layanan utama", CREAM),
     ("search", "Asesmen dan seleksi", "MHCU tiga tingkat, Fit and Proper Test, serta asesmen individu, kelompok, dan karier.",
      "Instrumen tervalidasi", SAND2),
     ("heart", "Dukungan kesehatan mental", "Konseling, EAP, dan psikolog di lokasi. Hasil individu rahasia, manajemen menerima data agregat.",
      "Bisa mulai sekarang", CREAM)]
cards = ""
for k, (ic, t, d, st, bg) in enumerate(R):
    x, rot = 108 + k * 590, (-1.5, 1.2, -1)[k]
    cards += f"""
<div class="card" style="left:{x}px;top:{420 + (0, 24, 6)[k]}px;width:540px;height:470px;padding:46px 44px;background:{bg};transform:rotate({rot}deg)">
  <div style="display:flex;align-items:center;justify-content:space-between">{icon(ic, 64, NAVY)}
    <span class="pill" style="background:{NAVY};color:{SAND2};font-size:18px">{st}</span></div>
  <div style="margin-top:26px;font-size:44px;font-weight:800;color:{NAVY};letter-spacing:-1px;line-height:1.1">{t}</div>
  <div style="margin-top:16px;font-size:24px;line-height:1.5;color:{MID}">{d}</div>
  <div style="position:absolute;left:44px;bottom:-34px;width:80px;height:80px;border-radius:50%;background:{NAVY};color:{SAND2};display:flex;
    align-items:center;justify-content:center;font-weight:900;font-size:34px;border:5px solid {SAND2}">0{k+1}</div>
</div>"""
HTML["ringkasan"] = page(f"""
{head("Ringkasan", "Memetakan, menjaga, dan mengembangkan tim", size=60,
      sub="Tiga layanan utama. Bisa dimulai terpisah, atau digabung dalam satu program.")}
{cards}
<div class="abs" style="left:108px;top:950px;width:1704px;display:flex;align-items:center;gap:18px;font-size:22px;font-weight:300">
  {icon("shield", 40, SAND2)}<span>Semua layanan ditangani psikolog berizin (SIPP), mengikuti Kode Etik Psikologi Indonesia (HIMPSI) dan UU No. 27 Tahun 2022 tentang Pelindungan Data Pribadi.</span></div>
""")

# ---------------------------------------------------------------- p8 Sekolah
S8 = [("shield", "Kepercayaan orang tua", "Orang tua kini lebih peduli pada kesehatan mental anak. Layanan psikologi di sekolah menjadi bukti nyata yang meningkatkan kepercayaan mereka."),
      ("search", "Deteksi dini, intervensi tepat", "Sistem early warning untuk mengenali isu emosional, kecemasan akademik, dan perilaku siswa secara terukur, sebelum menjadi krisis."),
      ("heart", "Guru yang didukung", "Kemitraan ini juga mengurangi beban guru dalam menghadapi dinamika perilaku murid, sehingga iklim sekolah aman, inklusif, dan kondusif.")]
cards = ""
for k, (ic, t, d) in enumerate(S8):
    cards += f"""
<div class="card" style="left:{108 + k * 590}px;top:{420 + (0, 30, 10)[k]}px;width:540px;height:500px;padding:54px 44px;background:{(CREAM, SAND2, CREAM)[k]};transform:rotate({(-1.5, 1.2, -1)[k]}deg)">
  {icon(ic, 70, NAVY)}
  <div style="margin-top:24px;font-size:42px;font-weight:800;color:{NAVY};letter-spacing:-1px;line-height:1.12">{t}</div>
  <div style="margin-top:18px;font-size:24px;line-height:1.55;color:{MID}">{d}</div>
</div>"""
HTML["p08_sekolah"] = page(f"""
{head("Untuk sekolah", "Kenapa sekolah bermitra dengan kami?", size=70)}
<div class="sticker" style="left:1640px;top:130px;width:190px;height:190px;font-size:26px;line-height:1.2;transform:rotate(9deg)">Siswa,<br>guru, dan<br>orang tua</div>
{cards}""")

# ---------------------------------------------------------------- p10 MHCU with price row
ROWS = ["Instrumen", "Review psikolog SIPP", "Laporan", "Konseling", "Harga"]
FIT = ["Pemetaan cepat seluruh pegawai", "Tindak lanjut cepat per individu", "Pegawai kunci dan kasus prioritas"]
TIERS = [("Skrining", "Gambaran cepat untuk banyak orang", ["DASS-21 online", "check", "Individual, 48 jam", "Tidak termasuk", "Rp ••• / orang"]),
         ("Flash", "Skrining plus sesi singkat", ["5 instrumen klinis", "check", "Laporan personal", "30 menit", "Rp ••• / orang"]),
         ("Deep", "Pemeriksaan paling lengkap", ["5 instrumen klinis", "check", "Laporan personal", "60 menit", "Rp ••• / orang"])]
tc = ""
for k, (name, sub, vals) in enumerate(TIERS):
    dark = k == 2
    x, w = 108 + k * 590, 550
    top = (470, 420, 370)[k]
    h = 1030 - top
    bg = f"linear-gradient(160deg,#0b3150,{NAVY})" if dark else (CREAM if k == 0 else SAND2)
    fg = "#fff" if dark else INK
    line = "rgba(255,255,255,.18)" if dark else "rgba(16,74,112,.15)"
    rh = (54, 62, 72)[k]

    def v(x_, dark=dark):
        if x_ == "check":
            return chk(dark)
        op = ".55" if x_ == "Tidak termasuk" else "1"
        return f'<span style="font-size:23px;font-weight:700;opacity:{op}">{x_}</span>'
    rows = "".join(f'<div style="height:{rh}px;display:flex;justify-content:space-between;align-items:center;border-top:2px solid {line}">'
                   f'<span style="font-size:16px;letter-spacing:1.5px;text-transform:uppercase;opacity:.7;width:170px">{r}</span>{v(val)}</div>'
                   for r, val in zip(ROWS, vals))
    tc += f"""
<div class="card" style="left:{x}px;top:{top}px;width:{w}px;height:{h}px;padding:30px 38px;background:{bg};color:{fg};{'border:4px solid ' + SAND2 if dark else ''}">
  <div style="display:flex;align-items:baseline;gap:16px"><div class="h" style="font-size:54px;letter-spacing:-1.5px;color:{SAND2 if dark else NAVY}">{name}</div>
    <div style="font-size:22px;font-weight:700;opacity:.5">0{k+1}</div></div>
  <div style="font-size:21px;margin:2px 0 12px;opacity:.8">{sub}</div>{rows}
  <div style="position:absolute;left:38px;right:38px;bottom:26px;padding:12px 20px;border-radius:18px;background:{'rgba(246,227,182,.16)' if dark else 'rgba(16,74,112,.08)'}">
    <div style="font-size:15px;letter-spacing:2px;text-transform:uppercase;opacity:.7">Cocok untuk</div>
    <div style="font-size:21px;font-weight:700;margin-top:2px">{FIT[k]}</div></div>
</div>"""
HTML["p10_mhcu"] = page(f"""
<div class="tag" style="top:160px">Asesmen</div>
<div class="abs h" style="left:108px;top:262px;font-size:80px">Mental Health Check-Up</div>
<div class="abs" style="left:108px;top:358px;width:1100px;font-size:25px;font-weight:300">Tiga tingkat, satu standar: instrumen tervalidasi dan laporan yang ditinjau psikolog berizin.</div>
<div class="sticker" style="left:1540px;top:150px;width:196px;height:196px;font-size:24px;line-height:1.2;transform:rotate(10deg)">Paling<br>lengkap<br>&darr;</div>
{tc}""")

# ---------------------------------------------------------------- p11-p14 MHCU flow (existing content image on a cream panel)
FLOW = ["Alur MHCU", "Instrumen DASS-21", "Tahapan konseling dan MHCU", "Penjadwalan dan booking"]
FLOW_PAGES = [("p11_alur", "Alur MHCU", "Dari daftar peserta sampai pengisian asesmen.", "MAHarKaILU0", 939, 719),
              ("p12_dass", "Instrumen DASS-21", "Kuesioner singkat untuk kondisi emosi peserta selama seminggu terakhir.", "MAHarKQMTuM", 1015, 707),
              ("p13_tahapan", "Tahapan konseling dan MHCU", "Urutan dari undangan sampai laporan personal diterima peserta.", "MAHZFMXZjHA", 879, 669),
              ("p14_jadwal", "Penjadwalan sesi dan booking", "Yang perlu disepakati sebelum MHCU berjalan.", "MAHZFKrMF-M", 937, 479)]
for idx, (key, title, sub, media, iw, ih) in enumerate(FLOW_PAGES):
    px, py, pw, ph = 108, 420, 1220, 610
    maxw, maxh = pw - 60, ph - 60
    sc = min(maxw / iw, maxh / ih)
    w, h = round(iw * sc, 1), round(ih * sc, 1)
    ix, iy = round(px + (pw - w) / 2, 1), round(py + (ph - h) / 2, 1)
    nav = "".join(
        f'<div style="display:flex;align-items:center;gap:18px;padding:18px 22px;margin-bottom:14px;border-radius:20px;'
        f'background:{SAND2 if j == idx else "rgba(255,255,255,.08)"};color:{NAVY if j == idx else "#fff"};'
        f'border:2px solid {SAND2 if j == idx else "rgba(255,255,255,.25)"}">'
        f'<div style="width:48px;height:48px;border-radius:50%;flex-shrink:0;display:flex;align-items:center;justify-content:center;font-weight:800;font-size:24px;'
        f'background:{NAVY if j == idx else "rgba(255,255,255,.15)"};color:{SAND2 if j == idx else "#fff"}">{j+1}</div>'
        f'<div style="font-size:23px;font-weight:{700 if j == idx else 500};line-height:1.25">{n}</div></div>'
        for j, n in enumerate(FLOW))
    extra = ""
    if key == "p14_jadwal":
        extra = (f'<div class="abs" style="left:1410px;top:820px;width:400px;padding:22px 24px;border-radius:22px;background:rgba(255,255,255,.08);'
                 f'border:2px dashed rgba(246,227,182,.7)"><div style="display:flex;gap:12px;align-items:center;color:{SAND2}">{icon("lock", 30, SAND2)}'
                 f'<span class="lab">Privasi peserta</span></div><div style="margin-top:8px;font-size:17px;line-height:1.45;font-weight:300">'
                 f'Data peserta hanya untuk keperluan teknis, tidak dipakai melatih model AI. Laporan akhir disetujui psikolog. Dilindungi UU PDP No. 27/2022.</div></div>')
    SLOTS.setdefault(key, []).append({"media": media, "left": ix, "top": iy, "width": w, "height": h, "rotation": 0})
    HTML[key] = page(f"""
{head("Asesmen &middot; MHCU", title, size=70, sub=sub)}
<div class="abs" style="left:{px}px;top:{py}px;width:{pw}px;height:{ph}px;border-radius:30px;background:#fff;box-shadow:0 26px 60px rgba(6,28,48,.35)"></div>
<div class="abs" style="left:1410px;top:{420}px;width:400px"><div class="lab" style="color:{SAND2};margin-bottom:16px">Alur MHCU &middot; {idx+1} dari 4</div>{nav}</div>
{extra}""")

# ---------------------------------------------------------------- Pemetaan talenta (B2) on p19
DL = [("map", "Mapping alignment", "Kerangka pemetaan disepakati bersama HC: tujuan, profil tiap job family, dan aspek yang diukur."),
      ("doc", "Rekomendasi dan group report", "Rekomendasi psikolog untuk setiap peserta, termasuk kecocokan job family, plus laporan kelompok."),
      ("grid", "Talent box", "Peserta dipetakan dalam 9 kotak menurut potensi (hasil tes) dan kinerja, lalu dikalibrasi bersama HC."),
      ("chart", "Talent analytics", "Pola per job family, lengkap dengan rekomendasi tindak lanjut.")]
dl = ""
for k, (ic, t, d) in enumerate(DL):
    x, y = 108 + (k % 2) * 560, 470 + (k // 2) * 275
    dl += f"""
<div class="card" style="left:{x}px;top:{y}px;width:530px;height:250px;padding:30px 34px;background:{CREAM if k in (0, 3) else SAND2}">
  <div style="display:flex;align-items:center;gap:16px">{icon(ic, 46, NAVY)}<div style="font-size:30px;font-weight:800;color:{NAVY};letter-spacing:-.5px">{k+1}. {t}</div></div>
  <div style="margin-top:14px;font-size:22px;line-height:1.5;color:{MID}">{d}</div></div>"""
spec = [("Psikolog", "1 sampai 2 psikolog PIO"), ("Sesi bersama HC", "4 sesi online"), ("Alat tes", "BFI, DISC, gaya kepemimpinan"),
        ("Perlu disiapkan", "Daftar peserta, job family, data kinerja")]
sp = "".join(f'<div style="display:flex;justify-content:space-between;gap:20px;padding:14px 0;border-top:2px solid rgba(255,255,255,.18)">'
             f'<span class="lab" style="opacity:.7;font-size:15px;width:150px">{a}</span><span style="font-size:21px;font-weight:600;text-align:right">{b}</span></div>'
             for a, b in spec)
HTML["talenta"] = page(f"""
{head("Asesmen &middot; Layanan utama", "Pendampingan Pemetaan Talenta", size=72,
      sub="Psikolog PIO membaca hasil tes setiap peserta, lalu menyusun peta talenta dan rekomendasi bersama tim HC.", sub_w=1080)}
{dl}
<div class="card" style="left:1290px;top:380px;width:520px;height:640px;padding:38px 40px;background:linear-gradient(160deg,#0b3150,{NAVY});color:#fff;border:4px solid {SAND2}">
  <div class="lab" style="color:{SAND2}">Investasi pendampingan</div>
  <div class="h" style="font-size:72px;margin-top:10px;color:{SAND2}">Rp •••</div>
  <div style="font-size:22px;opacity:.85;margin:6px 0 22px">untuk pemetaan hingga 300 karyawan</div>{sp}
  <div style="margin-top:18px;font-size:18px;line-height:1.45;opacity:.75">Harga tes dihitung terpisah, per peserta.</div>
</div>
<div class="sticker" style="left:1640px;top:140px;width:180px;height:180px;font-size:22px;line-height:1.2;transform:rotate(-8deg)">Luaran<br>yang sama<br>untuk semua</div>
""")

# ---------------------------------------------------------------- Contoh luaran 1 (B3)
ma = [("Kepribadian", "BFI", "Kecocokan dengan profil job family"), ("Gaya kerja", "DISC", "Cara kerja dalam tim"),
      ("Kepemimpinan", "Gaya kepemimpinan", "Kecenderungan memimpin"), ("Kinerja", "Data penilaian kinerja", "Sumbu kinerja talent box")]
trs = "".join(f"<tr><td><b>{a}</b></td><td>{b}</td><td>{c}</td></tr>" for a, b, c in ma)
bars = [("Sangat sesuai", 120, NAVY), ("Sesuai dengan pengembangan", 115, LIGHT), ("Lebih sesuai job family lain", 34, "#b3a37c"), ("Perlu perhatian", 31, "#cd5d44")]
br = "".join(f'<div style="margin-bottom:16px"><div style="display:flex;justify-content:space-between;font-size:20px;color:{INK}"><span>{a}</span><b>{n} orang</b></div>'
             f'<div style="height:22px;border-radius:11px;background:rgba(16,74,112,.10);margin-top:6px"><div style="height:22px;border-radius:11px;width:{n/120*100:.0f}%;background:{c}"></div></div></div>'
             for a, n, c in bars)
HTML["contoh1"] = page(f"""
{head("Contoh luaran &middot; 1 dan 2", "Seperti apa hasil pendampingannya", size=64)}
<div class="badge" style="left:1490px;top:178px;transform:rotate(4deg)">Contoh dengan data fiktif</div>
<div class="abs" style="left:108px;top:400px;width:980px">
  <div class="lab" style="color:{SAND2};margin-bottom:12px">Luaran 1 &middot; Mapping alignment</div>
  <table class="t"><tr><th>Aspek</th><th>Diukur dengan</th><th>Dipakai untuk</th></tr>{trs}</table>
  <div style="margin-top:14px;font-size:19px;font-weight:300;opacity:.85">Disepakati pada sesi pertama bersama HC, sebelum tes dimulai.</div>
</div>
<div class="card" style="left:1140px;top:395px;width:670px;height:285px;padding:24px 34px">
  <div class="lab" style="color:{MID}">Luaran 2 &middot; Rekomendasi per peserta</div>
  <div style="display:flex;justify-content:space-between;align-items:center;margin-top:8px"><div style="font-size:30px;font-weight:800;color:{NAVY}">Karyawan Contoh A</div>
    <span class="pill" style="background:{NAVY};color:{SAND2};font-size:17px">Sangat sesuai</span></div>
  <div style="font-size:19px;color:{MID}">Job family operasional dan layanan</div>
  <div style="display:grid;grid-template-columns:150px 1fr;row-gap:8px;margin-top:14px;font-size:20px;color:{INK}">
    <span style="opacity:.6">Kekuatan</span><b>Tenang di bawah tekanan, teliti</b>
    <span style="opacity:.6">Dikembangkan</span><b>Mendelegasikan tugas</b>
    <span style="opacity:.6">Rekomendasi</span><b>Coaching delegasi dalam 6 bulan</b></div>
</div>
<div class="card" style="left:1140px;top:700px;width:670px;height:340px;padding:24px 34px">
  <div class="lab" style="color:{MID};margin-bottom:12px">Luaran 2 &middot; Group report, 300 peserta</div>{br}
</div>""")

# ---------------------------------------------------------------- Contoh luaran 2 (B3)
box = [["Berpotensi, belum tampil", 14, "#f6e3b6"], ["Berkembang pesat", 28, "#e8d4ab"], ["Bintang", 18, NAVY],
       ["Perlu arahan", 22, "#fdfaf1"], ["Andalan", 96, "#f6e3b6"], ["Profesional kuat", 41, "#e8d4ab"],
       ["Perlu perhatian", 9, "#f3c9bd"], ["Pelaksana", 47, "#fdfaf1"], ["Ahli teknis", 25, "#f6e3b6"]]
cells = "".join(f'<div style="background:{c};border-radius:16px;padding:14px 16px;display:flex;flex-direction:column;justify-content:space-between;'
                f'color:{"#fff" if c == NAVY else INK}"><div style="font-size:18px;font-weight:600;line-height:1.2">{t}</div>'
                f'<div style="font-size:38px;font-weight:800;color:{SAND2 if c == NAVY else NAVY}">{n}</div></div>' for t, n, c in box)
ta = [("Operasional dan layanan", 120, 48, 14, "Pelatihan layanan pelanggan, 30 orang"), ("Keuangan dan risiko", 80, 32, 8, "Penguatan analisis risiko, 12 orang"),
      ("Pemasaran dan penjualan", 60, 25, 6, "Coaching komunikasi, 10 orang"), ("Fungsi pendukung", 40, 15, 3, "Mentoring teknis TI dan keuangan")]
trs = "".join(f"<tr><td><b>{a}</b></td><td style='text-align:center'>{b}</td><td style='text-align:center'>{c}</td><td style='text-align:center'>{d}</td><td>{e}</td></tr>"
              for a, b, c, d, e in ta)
HTML["contoh2"] = page(f"""
{head("Contoh luaran &middot; 3 dan 4", "Talent box dan talent analytics", size=64)}
<div class="badge" style="left:1490px;top:178px;transform:rotate(4deg)">Contoh dengan data fiktif</div>
<div class="abs" style="left:108px;top:400px;width:700px">
  <div class="lab" style="color:{SAND2};margin-bottom:12px">Luaran 3 &middot; Talent box seluruh peserta</div>
  <div style="display:flex;gap:12px">
    <div style="writing-mode:vertical-rl;transform:rotate(180deg);font-size:17px;letter-spacing:2px;text-transform:uppercase;text-align:center;opacity:.8">Potensi &rarr;</div>
    <div style="flex:1;display:grid;grid-template-columns:repeat(3,1fr);grid-template-rows:repeat(3,165px);gap:10px">{cells}</div></div>
  <div style="margin:10px 0 0 30px;font-size:17px;letter-spacing:2px;text-transform:uppercase;text-align:center;opacity:.8">Kinerja &rarr;</div>
</div>
<div class="abs" style="left:870px;top:400px;width:940px">
  <div class="lab" style="color:{SAND2};margin-bottom:12px">Luaran 4 &middot; Talent analytics per job family</div>
  <table class="t"><tr><th>Job family</th><th>Peserta</th><th>Sangat sesuai</th><th>Perlu perhatian</th><th>Tindak lanjut</th></tr>{trs}</table>
  <div style="margin-top:16px;font-size:19px;font-weight:300;opacity:.85">Nama job family hanya contoh. Pemetaan memakai job family organisasi Anda, disepakati saat mapping alignment.</div>
</div>""")

# ---------------------------------------------------------------- Pilihan alat ukur (B4) on p21
au = [("Kepribadian", "Big Five Inventory (BFI)", "Lima dimensi kepribadian", "Kecocokan dengan profil jabatan"),
      ("Gaya kerja", "DISC", "Gaya kerja dan komunikasi dalam empat tipe", "Cara kerja dalam tim"),
      ("Kepemimpinan", "Gaya kepemimpinan", "Profil gaya memimpin", "Kesiapan posisi pimpinan"),
      ("Kesehatan mental", "DASS-21, CBI, SWLS", "Depresi, kecemasan, stres, kelelahan kerja, kepuasan hidup", "MHCU dan tindak lanjut konseling"),
      ("Kinerja", "Data penilaian kinerja organisasi", "Hasil kerja aktual", "Sumbu kinerja talent box")]
trs = "".join(f"<tr><td><b>{a}</b></td><td>{b}</td><td>{c}</td><td>{d}</td></tr>" for a, b, c, d in au)
HTML["alat_ukur"] = page(f"""
{head("Asesmen &middot; Alat ukur", "Alat ukur yang kami gunakan", size=70,
      sub="Setiap hasil tes dibaca psikolog sebelum masuk ke laporan dan rekomendasi.")}
<div class="abs" style="left:108px;top:440px;width:1704px">
  <table class="t"><tr><th style="width:230px">Aspek</th><th style="width:420px">Alat ukur</th><th>Yang diukur</th><th style="width:420px">Dipakai untuk</th></tr>{trs}</table>
</div>
<div class="abs" style="left:108px;top:960px;display:flex;gap:16px;align-items:center">
  <span class="pill" style="background:{SAND2};color:{NAVY}">Harga tes: Rp ••• per peserta per tes</span>
  <span style="font-size:20px;font-weight:300">Tes dikerjakan online. Laporan per peserta dalam bahasa yang mudah dipahami.</span></div>
""")

# ---------------------------------------------------------------- Fit and Proper Test (B5) on p15
fp = ["Rubrik kompetensi disusun bersama HC", "Diskusi kelompok (LGD) dengan studi kasus", "Wawancara terstruktur oleh psikolog",
      "Tes kepribadian BFI dan DISC", "Laporan dan rekomendasi per kandidat"]
fl = "".join(f'<div style="display:flex;gap:18px;align-items:center;padding:15px 0;border-top:2px solid rgba(16,74,112,.12)">'
             f'<div style="width:46px;height:46px;border-radius:50%;background:{NAVY};color:{SAND2};display:flex;align-items:center;justify-content:center;font-weight:800;font-size:22px;flex-shrink:0">{k+1}</div>'
             f'<div style="font-size:24px;font-weight:600;color:{INK}">{t}</div></div>' for k, t in enumerate(fp))
HTML["p15_fpt"] = page(f"""
{head("Asesmen &middot; Seleksi", "Fit and Proper Test", size=76,
      sub="Untuk posisi kunci yang butuh asesmen lebih dalam. Layanan yang sama kami siapkan untuk Bank Indonesia.", sub_w=900)}
<div class="card" style="left:108px;top:505px;width:860px;height:470px;padding:22px 38px">
  <div class="lab" style="color:{MID};margin-bottom:8px">Isi layanan</div>{fl}</div>
<div class="abs" style="left:108px;top:995px;display:flex;gap:14px;align-items:center">
  <span class="pill" style="background:{SAND2};color:{NAVY}">Rp ••• / per 6 kandidat</span>
  <span style="font-size:19px;font-weight:300">Jumlah kandidat ditentukan bersama HC. Bisa memakai hasil tes pemetaan, tanpa tes ulang.</span></div>
{polaroid("p15_fpt", "MAHaYzH9Ceg", 1040, 330, 780, 560, 3, pad=20, bottom=90, caption="Fit and Proper Test daring bersama Bank Indonesia")}
""")

# ---------------------------------------------------------------- p16 Asesmen (merges p19's test list)
A16 = [("users", "Asesmen individual", "Ditangani psikolog berpengalaman, untuk gambaran mendalam tentang potensi dan karakteristik individu.",
        ["Tes IQ", "Minat bakat", "Kesiapan sekolah", "Transisi karier", "Profiling", "Tumbuh kembang"]),
       ("org", "Asesmen kelompok", "Penyusunan asesmen, penyaringan, dan penjurian kelompok oleh psikolog dan praktisi asesmen.",
        ["Seleksi", "Penjurian", "Pemetaan massal", "Pemetaan talenta"]),
       ("book", "Asesmen materi", "Telaah bahan ajar, modul, dan artikel ilmiah oleh psikolog dan peneliti, agar materi sesuai tujuannya.",
        ["Modul", "Bahan ajar", "Artikel ilmiah"])]
cards = ""
for k, (ic, t, d, chips) in enumerate(A16):
    ch = "".join(f'<span class="pill" style="background:{NAVY};color:{SAND2};font-size:17px;padding:8px 16px;margin:0 8px 10px 0">{c}</span>' for c in chips)
    cards += f"""
<div class="card" style="left:{108 + k * 590}px;top:{440 + (0, 24, 8)[k]}px;width:540px;height:540px;padding:46px 40px;background:{(CREAM, SAND2, CREAM)[k]};transform:rotate({(-1.2, 1, -.8)[k]}deg)">
  {icon(ic, 60, NAVY)}
  <div style="margin-top:18px;font-size:40px;font-weight:800;color:{NAVY};letter-spacing:-1px">{t}</div>
  <div style="margin-top:12px;font-size:23px;line-height:1.5;color:{MID}">{d}</div>
  <div style="position:absolute;left:40px;right:30px;bottom:30px">{ch}</div></div>"""
HTML["p16_asesmen"] = page(f"""
{head("Asesmen", "Tiga jenis layanan asesmen", size=76, sub="Pengukuran psikologis yang komprehensif, untuk anak, remaja, hingga dewasa.")}
{cards}""")


# ---------------------------------------------------------------- generic service page
def service(key, tag, title, lead, rows, media, size=70, caption="", rot=3, extra=""):
    rw = "".join(f'<div style="display:flex;gap:24px;padding:14px 0;border-top:2px solid rgba(16,74,112,.12)">'
                 f'<span class="lab" style="color:{MID};width:170px;flex-shrink:0;padding-top:4px">{a}</span>'
                 f'<span style="font-size:22px;line-height:1.45;color:{INK};font-weight:500">{b}</span></div>' for a, b in rows)
    lines = title.count("<br>") + 1
    ttop = 262
    ltop = ttop + size * 1.05 * lines + 18
    ctop = ltop + 140
    HTML[key] = page(f"""
<div class="tag" style="top:160px">{tag}</div>
<div class="abs h" style="left:108px;top:{ttop}px;font-size:{size}px;width:1000px;letter-spacing:-{size/36:.1f}px">{title}</div>
<div class="abs lead" style="left:108px;top:{ltop:.0f}px;width:960px;font-size:24px">{lead}</div>
<div class="card" style="left:108px;top:{ctop:.0f}px;width:960px;padding:14px 38px 18px">{rw}</div>
{polaroid(key, media, 1180, 200, 620, 700, rot, caption=caption)}
{extra}""")


service("p17_career", "Asesmen &middot; Sekolah", "Assessment<br>Career Readiness",
        "Mengukur kesiapan siswa menghadapi pendidikan lanjutan dan dunia kerja.",
        [("Mengukur", "Minat karier, kepribadian kerja, pengambilan keputusan karier, dan kesiapan mental menghadapi transisi"),
         ("Instrumen", "Tes inteligensi, tes minat karier, dan tes kepribadian"),
         ("Durasi", "± 90–150 menit per sesi, klasikal per kelas atau individual"),
         ("Luaran", "Laporan per siswa, rekap untuk sekolah, dan sesi feedback (opsional)")], "MAHKtLZ9LDk")

# ---------------------------------------------------------------- p18 Katalog paket asesmen (tiers)
KR = ["Asesmen klasikal", "Laporan hasil per siswa", "Rekap dan rekomendasi untuk sekolah", "Konseling hasil untuk orang tua", "Harga"]
KT = [("Dasar", ["check", "check", "-", "-", "Rp ••• / siswa"]), ("Standar", ["check", "check", "check", "-", "Rp ••• / siswa"]),
      ("Lengkap", ["check", "check", "check", "check", "Rp ••• / siswa"])]
tc = ""
for k, (name, vals) in enumerate(KT):
    dark = k == 2
    top = (470, 430, 390)[k]
    bg = f"linear-gradient(160deg,#0b3150,{NAVY})" if dark else (CREAM if k == 0 else SAND2)
    line = "rgba(255,255,255,.18)" if dark else "rgba(16,74,112,.15)"

    def vv(x_, dark=dark):
        return chk(dark) if x_ == "check" else (dash() if x_ == "-" else f'<span style="font-size:23px;font-weight:700">{x_}</span>')
    rows = "".join(f'<div style="height:78px;display:flex;justify-content:space-between;align-items:center;gap:16px;border-top:2px solid {line}">'
                   f'<span style="font-size:20px;line-height:1.25;opacity:.85">{r}</span>{vv(v)}</div>' for r, v in zip(KR, vals))
    tc += f"""
<div class="card" style="left:{108 + k * 590}px;top:{top}px;width:550px;height:{1030 - top}px;padding:34px 40px;background:{bg};color:{'#fff' if dark else INK};{'border:4px solid ' + SAND2 if dark else ''}">
  <div class="h" style="font-size:56px;letter-spacing:-1.5px;color:{SAND2 if dark else NAVY};margin-bottom:18px">{name}</div>{rows}</div>"""
HTML["p18_katalog"] = page(f"""
{head("Asesmen &middot; Sekolah", "Katalog paket asesmen", size=76, sub="Tiga paket, bisa dipilih sesuai kebutuhan sekolah.")}
<div class="sticker" style="left:1560px;top:170px;width:190px;height:190px;font-size:24px;line-height:1.2;transform:rotate(10deg)">Paling<br>lengkap<br>&darr;</div>
{tc}""")

# ---------------------------------------------------------------- p20 Tumbuh kembang (merges p21)
asp = "".join(f'<span class="pill" style="background:{SAND2};color:{NAVY};margin:0 10px 12px 0">{a}</span>'
              for a in ["Komunikasi", "Motorik kasar", "Motorik halus", "Pemecahan masalah", "Personal-sosial"])
why = "".join(f'<div style="display:flex;gap:14px;margin-bottom:12px;font-size:23px;line-height:1.45">{chk()}<span>{t}</span></div>'
              for t in ["Usia 0–5 tahun adalah masa emas, perkembangan otak sangat pesat",
                        "Melihat lebih awal apakah perkembangan sesuai usia, agar dukungan diberikan dini",
                        "Mengenali kekuatan anak, bukan hanya kekurangannya"])
HTML["p20_tumbuh"] = page(f"""
{head("Asesmen &middot; Anak usia 0–5 tahun", "Skrining tumbuh kembang", size=76)}
<div class="card" style="left:108px;top:400px;width:1000px;height:330px;padding:32px 40px;color:{INK}">
  <div class="lab" style="color:{MID};margin-bottom:16px">Mengapa perlu skrining?</div>{why}</div>
<div class="abs" style="left:108px;top:770px;width:1000px">
  <div class="lab" style="color:{SAND2}">Alat ukur</div>
  <div style="font-size:30px;font-weight:700;margin:6px 0 16px">ASQ-3 (Ages &amp; Stages Questionnaires, 3rd edition)</div>{asp}</div>
<div class="card" style="left:1180px;top:340px;width:630px;height:330px;padding:34px 40px;background:linear-gradient(160deg,#0b3150,{NAVY});color:#fff;border:4px solid {SAND2}">
  <div class="lab" style="color:{SAND2}">Hal penting</div>
  <div style="font-size:34px;font-weight:800;margin:8px 0 14px">Skrining tumbuh kembang bukan tes IQ.</div>
  <div style="font-size:22px;line-height:1.6;opacity:.9">Tidak ada nilai lulus atau gagal.<br>Tidak untuk membandingkan antaranak.<br>Bukan label, bukan vonis.</div></div>
<div class="card" style="left:1180px;top:700px;width:630px;height:330px;padding:32px 40px;background:{SAND2};color:{INK}">
  <div class="lab" style="color:{MID}">Seberapa sering?</div>
  <div style="font-size:34px;font-weight:800;color:{NAVY};margin:8px 0 12px">Minimal 6 bulan sekali</div>
  <div style="font-size:22px;line-height:1.6">0–12 bulan: tiap 2–4 bulan<br>1–5 tahun: tiap 6 bulan</div>
  <div style="font-size:19px;font-style:italic;margin-top:12px;color:{MID}">Perkembangan anak terus berubah. Hasil hari ini tidak berlaku selamanya.</div></div>
""")

# ---------------------------------------------------------------- Alur dukungan kesehatan mental (B7) on p27
st = [("search", "Skrining", "Karyawan mengikuti skrining online."), ("doc", "Tindak lanjut", "Hasil yang perlu perhatian dilanjutkan ke MHCU Flash atau Deep."),
      ("chat", "Konseling", "Konseling lanjutan atau EAP sesuai kebutuhan karyawan."), ("chart", "Laporan untuk HC", "HC menerima laporan agregat. Hasil individu hanya untuk karyawan dan psikolog.")]
road = ""
for k, (ic, t, d) in enumerate(st):
    x = 108 + k * 432
    road += f"""
<div class="abs" style="left:{x}px;top:400px;width:400px">
  <div style="display:flex;align-items:center;gap:14px"><div style="width:76px;height:76px;border-radius:50%;background:{SAND2};color:{NAVY};display:flex;align-items:center;
    justify-content:center;font-weight:900;font-size:34px;box-shadow:0 10px 24px rgba(0,0,0,.3)">{k+1}</div>{icon(ic, 46, SAND2)}</div>
  <div style="font-size:36px;font-weight:800;margin-top:16px">{t}</div>
  <div style="font-size:22px;line-height:1.5;font-weight:300;margin-top:8px;width:360px">{d}</div></div>"""
road += (f'<svg class="abs" style="left:0;top:0" width="1920" height="1080"><path d="M200 438 H1520" fill="none" stroke="{SAND2}" stroke-width="6" '
         f'stroke-dasharray="4 20" stroke-linecap="round" opacity=".8"/></svg>')
op = [("EAP Korporat", "Kontrak bulanan untuk seluruh pegawai: kuota sesi, MHCU 2 kali setahun, laporan agregat.", "Rp ••• / bulan"),
      ("Paket konseling 3 bulan", "15, 24, atau 36 sesi online 60 menit untuk pegawai tertentu.", "Rp ••• / paket"),
      ("Workshop lingkungan kerja sehat", "Tatap muka, dipandu psikolog dan co-fasilitator.", "Rp ••• / sesi")]
oc = "".join(f"""
<div class="card" style="left:{108 + k * 580}px;top:720px;width:550px;height:290px;padding:30px 36px;background:{(CREAM, SAND2, CREAM)[k]}">
  <div style="font-size:30px;font-weight:800;color:{NAVY}">{t}</div>
  <div style="font-size:21px;line-height:1.5;color:{MID};margin-top:10px">{d}</div>
  <div style="position:absolute;left:36px;bottom:28px"><span class="pill" style="background:{NAVY};color:{SAND2}">{p}</span></div></div>""" for k, (t, d, p) in enumerate(op))
HTML["p27_alur"] = page(f"""
{head("Konseling &middot; Alur", "Alur dukungan kesehatan mental karyawan", size=64, top_tag=150)}
{road}
<div class="abs lab" style="left:108px;top:680px;color:{SAND2}">Pilihan layanan lanjutan</div>
{oc}""")

# ---------------------------------------------------------------- p28 Konseling individu & pasangan
K28 = [("heart", "Konseling individual", "Eksplorasi diri dan penyelesaian masalah personal maupun akademik."),
       ("users", "Konseling pasangan", "Pengelolaan konflik, masalah hubungan, dan pengembangan sebagai pasangan.")]
kc = "".join(f"""
<div class="card" style="left:108px;top:{470 + k * 270}px;width:960px;height:240px;padding:34px 40px;background:{(CREAM, SAND2)[k]};display:flex;gap:30px;align-items:flex-start">
  {icon(ic, 64, NAVY)}<div><div style="font-size:38px;font-weight:800;color:{NAVY}">{t}</div>
  <div style="font-size:23px;line-height:1.5;color:{MID};margin-top:8px">{d}</div>
  <div style="margin-top:14px"><span class="pill" style="background:{NAVY};color:{SAND2};font-size:17px">Online atau tatap muka &middot; 60 menit</span></div></div></div>"""
             for k, (ic, t, d) in enumerate(K28))
HTML["p28_konseling"] = page(f"""
{head("Konseling", "Konseling individu dan pasangan", size=56,
      sub="Ditangani psikolog tersertifikasi HIMPSI yang berpengalaman di area kasus masing-masing.", sub_w=960)}
{kc}
{polaroid("p28_konseling", "MAG_V4SBhE0", 1180, 260, 620, 680, 3)}""")

# ---------------------------------------------------------------- p24 paket konseling 3 bulan
PR = ["Sesi konseling online 1-on-1", "Cakupan", "Skrining MHCU", "Psikoedukasi", "Harga"]
PT = [("Jeda", ["15 sesi, 60 menit", "± 5 pegawai × 3 sesi", "-", "1 webinar online", "Rp •••"]),
      ("Tumbuh", ["24 sesi, 60 menit", "± 8 pegawai × 3 sesi", "1x baseline + laporan agregat", "1 webinar online", "Rp •••"]),
      ("Seperjalanan", ["36 sesi, 60 menit", "± 12 pegawai × 3 sesi", "2x pre dan post + laporan individu", "1 seminar tatap muka", "Rp •••"])]
tc = ""
for k, (name, vals) in enumerate(PT):
    dark = k == 1
    top = (450, 400, 450)[k]
    bg = f"linear-gradient(160deg,#0b3150,{NAVY})" if dark else (CREAM if k == 0 else SAND2)
    line = "rgba(255,255,255,.18)" if dark else "rgba(16,74,112,.15)"
    rows = "".join(f'<div style="min-height:76px;padding:10px 0;display:flex;flex-direction:column;justify-content:center;border-top:2px solid {line}">'
                   f'<span style="font-size:15px;letter-spacing:1.5px;text-transform:uppercase;opacity:.65">{r}</span>'
                   f'<span style="font-size:{26 if r == "Harga" else 22}px;font-weight:700;margin-top:2px">{dash() if v == "-" else v}</span></div>'
                   for r, v in zip(PR, vals))
    tc += f"""
<div class="card" style="left:{108 + k * 590}px;top:{top}px;width:550px;height:{1040 - top}px;padding:32px 40px;background:{bg};color:{'#fff' if dark else INK};{'border:4px solid ' + SAND2 if dark else ''}">
  <div class="h" style="font-size:52px;letter-spacing:-1.5px;color:{SAND2 if dark else NAVY};margin-bottom:12px">{name}</div>{rows}</div>"""
HTML["p24_paket"] = page(f"""
{head("Konseling &middot; Paket 3 bulan", "Paket konseling untuk kantor, sekolah, dan komunitas", size=58,
      sub="Berlaku 3 bulan sejak SPK. Hasil individu tetap rahasia antara pegawai dan psikolog.", sub_w=1200)}
<div class="badge" style="left:760px;top:372px;transform:rotate(-3deg);z-index:5">Pilihan yang kami sarankan</div>
{tc}""")

# ---------------------------------------------------------------- p25 EAP
inc = "".join(f'<div style="display:flex;gap:14px;align-items:center;padding:10px 0;font-size:22px">{chk(True)}<span>{t}</span></div>'
              for t in ["10 sesi konseling per bulan", "MHCU 2 kali setahun", "Laporan agregat anonim", "Webinar setiap kuartal", "Kontrak 12 bulan"])
why = [("cal", "Satu kontrak bulanan", "Harga mengikuti jumlah pegawai yang dicakup."), ("clock", "Bisa bercerita kapan pun", "Pegawai tidak perlu menunggu anggaran baru."),
       ("lock", "Rahasia terjaga", "Manajemen hanya menerima data agregat. Data pribadi tetap rahasia."), ("card", "Fleksibel", "Sesi di atas kuota ditagih per sesi.")]
wy = "".join(f'<div style="display:flex;gap:22px;align-items:flex-start;margin-bottom:30px">{icon(ic, 50, SAND2)}<div><div style="font-size:30px;font-weight:800">{t}</div>'
             f'<div style="font-size:22px;font-weight:300;opacity:.9;margin-top:4px">{d}</div></div></div>' for ic, t, d in why)
HTML["p25_eap"] = page(f"""
{head("Konseling &middot; Untuk organisasi besar", "EAP Korporat", size=80, sub="Employee Assistance Program: ruang aman bagi pegawai, data agregat bagi manajemen.", sub_w=900)}
<div class="card" style="left:108px;top:470px;width:620px;height:540px;padding:38px 44px;background:linear-gradient(160deg,#0b3150,{NAVY});color:#fff;border:4px solid {SAND2}">
  <div class="lab" style="color:{SAND2}">Investasi</div>
  <div style="display:flex;align-items:baseline;gap:12px;margin-top:6px"><span class="h" style="font-size:74px;color:{SAND2}">Rp •••</span><span style="font-size:26px;opacity:.85">/ bulan</span></div>
  <div style="font-size:21px;opacity:.85;margin-bottom:14px">untuk 300 pegawai</div>{inc}</div>
<div class="abs" style="left:830px;top:470px;width:980px">{wy}</div>
<div class="abs" style="left:830px;top:930px;width:980px;font-size:19px;font-weight:300;opacity:.85">Harga per bulan menyesuaikan jumlah pegawai, tidak dikenai PPN. Kuota sesi dan jadwal MHCU disepakati di SPK.</div>
""")

# ---------------------------------------------------------------- p29 kelompok
GR = ["Konseling kelompok per wilayah, 5–8 orang per sesi", "2 putaran MHCU (awal dan tindak lanjut)", "Konseling 1-on-1, kuota disepakati",
      "Kegiatan tatap muka di lokasi klien", "Harga"]
GT = [("Mindful", ["check", "check", "-", "-", "Rp •••"]), ("Peaceful", ["check", "check", "check", "-", "Rp •••"]), ("Serenity", ["check", "check", "check", "check", "Rp •••"])]
tc = ""
for k, (name, vals) in enumerate(GT):
    dark = k == 2
    top = (470, 430, 390)[k]
    bg = f"linear-gradient(160deg,#0b3150,{NAVY})" if dark else (CREAM if k == 0 else SAND2)
    line = "rgba(255,255,255,.18)" if dark else "rgba(16,74,112,.15)"

    def vv(x_, dark=dark):
        return chk(dark) if x_ == "check" else (dash() if x_ == "-" else f'<span style="font-size:24px;font-weight:700">{x_}</span>')
    rows = "".join(f'<div style="height:80px;display:flex;justify-content:space-between;align-items:center;gap:16px;border-top:2px solid {line}">'
                   f'<span style="font-size:19px;line-height:1.25;opacity:.85">{r}</span>{vv(v)}</div>' for r, v in zip(GR, vals))
    tc += f"""
<div class="card" style="left:{108 + k * 590}px;top:{top}px;width:550px;height:{1030 - top}px;padding:34px 40px;background:{bg};color:{'#fff' if dark else INK};{'border:4px solid ' + SAND2 if dark else ''}">
  <div class="h" style="font-size:56px;letter-spacing:-1.5px;color:{SAND2 if dark else NAVY};margin-bottom:16px">{name}</div>{rows}</div>"""
HTML["p29_kelompok"] = page(f"""
{head("Konseling &middot; Pendampingan kelompok", "Program pendampingan kelompok", size=72, sub="Tiga pilihan paket untuk tim yang tersebar di beberapa wilayah.")}
{tc}""")

# ---------------------------------------------------------------- workshops and programs
service("p26_inhouse", "Konseling &middot; Teman Jeda", "In-house Psychologist",
        "Psikolog sebagai support system di lingkungan kerja: konseling individual yang aman, profesional, dan rahasia.",
        [("Format", "Konseling individual tatap muka atau online, ± 50–60 menit per sesi"),
         ("Metode", "Konseling psikologis sesuai kebutuhan dan kondisi tiap karyawan"),
         ("Fasilitator", "Psikolog atau tim psikologi berpengalaman"),
         ("Akses", "Sesi terjadwal, psychological office hours, atau rujukan HC sesuai mekanisme yang disepakati")], "MAEsg7Ei7t8")
service("p32_hwe", "Pembelajaran &middot; Teman Jeda", "Healthy Working<br>Environment Workshop",
        "Membantu karyawan menjadi rekan kerja yang peka dan suportif: mengenali tanda butuh dukungan, merespons tanpa menghakimi, dan tahu ke mana merujuk.",
        [("Format", "Workshop klasikal 1 hari, ± 90–120 menit"), ("Metode", "Presentasi interaktif, diskusi terpandu, simulasi reflektif"),
         ("Fasilitator", "Psikolog atau tim psikologi berpengalaman"), ("Opsional", "Ringkasan materi berupa infografis atau leaflet")], "MADatcJ6nD0", size=60)
service("p34_career", "Pembelajaran &middot; Sekolah", "Workshop Career<br>Readiness 101",
        "Membangun kesiapan karier siswa secara bertahap: mengenal minat, bakat, nilai, dan kepribadian, lalu menyusun langkah konkret ke dunia kerja atau studi lanjut.",
        [("Format", "Workshop klasikal 1 hari, ± 90–120 menit"), ("Metode", "Presentasi interaktif, diskusi terpandu, simulasi reflektif"),
         ("Fasilitator", "Psikolog atau tim psikologi berpengalaman"), ("Opsional", "Ringkasan materi berupa infografis atau leaflet")], "MAHGchScyWw", size=60)
service("p35_gadget", "Pembelajaran &middot; Sekolah", "Gadget Addiction:<br>Prevention &amp; Management",
        "Penggunaan gadget dan media digital yang sehat: tanda kecanduan, dampaknya pada kesehatan mental dan akademik, serta strategi manajemen diri.",
        [("Format", "Workshop klasikal, 60–90 menit"), ("Metode", "Presentasi interaktif, studi kasus, diskusi kelompok, simulasi reflektif"),
         ("Fasilitator", "Psikolog atau tim psikologi berpengalaman"), ("Opsional", "Sesi khusus orang tua atau guru, ringkasan materi")], "MAEfsU2TRrA", size=60)
service("p36_sexed", "Pembelajaran &middot; Sekolah", "Sexual Education",
        "Edukasi kesehatan reproduksi yang sesuai usia: perkembangan diri, batasan personal, consent, dan pencegahan risiko, dengan pendekatan yang aman bagi siswa.",
        [("Format", "Workshop klasikal, ± 90–120 menit per sesi"), ("Metode", "Presentasi interaktif, diskusi terpandu, permainan reflektif"),
         ("Materi", "Disesuaikan dengan kurikulum, kebijakan sekolah, dan norma yang berlaku"), ("Fasilitator", "Psikolog berlisensi dan berpengalaman")], "MADGvxNRczA")
service("p37_upstander", "Pembelajaran &middot; Sekolah", "UpStander Workshop:<br>Bullying Prevention",
        "Pencegahan bullying dengan dua lapis: penguatan kapasitas siswa dan iklim sosial sekolah (norma anti-bullying, peran bystander, dukungan sebaya).",
        [("Format", "Workshop klasikal, ± 90–120 menit per sesi"), ("Metode", "Presentasi interaktif, diskusi terpandu, permainan reflektif"),
         ("Opsional", "Pembentukan atau penguatan program peer support"), ("Fasilitator", "Psikolog atau tim psikologi berpengalaman")], "MAEzldNz5vw", size=60)
service("p38_parenting", "Pembelajaran &middot; Sekolah", "Parenting Class:<br>Parent-Child Interaction",
        "Membantu orang tua memahami pola interaksi yang sehat, empati, dan komunikasi efektif dengan anak, agar sekolah dan orang tua bermitra lebih kuat.",
        [("Format", "Workshop klasikal 1 hari, ± 90–120 menit"), ("Metode", "Presentasi interaktif, diskusi terpandu, simulasi reflektif"),
         ("Fasilitator", "Psikolog atau tim psikologi berpengalaman")], "MAEI3dtpLPg", size=60)
service("p39_teambuilding", "Pembelajaran", "Team-Building Package",
        "Memperkuat komunikasi, kolaborasi, kepercayaan, dan dinamika tim melalui aktivitas experiential yang menyenangkan dan reflektif.",
        [("Durasi", "± 2–4 jam, atau disesuaikan dengan kebutuhan organisasi"), ("Metode", "Games dan challenges, simulasi, aktivitas kolaboratif, refleksi"),
         ("Fokus", "Komunikasi, trust, kolaborasi, problem solving, kepemimpinan, kekompakan tim"), ("Fasilitator", "Psikolog berlisensi dan berpengalaman")], "MAEJCqyVsIg")
service("p41_art", "Pengalaman &middot; Teman Jeda", "Art-Based Wellbeing",
        "Aktivitas seni sebagai ruang jeda yang aman: ekspresi diri, refleksi, dan eksplorasi emosi untuk mengelola tuntutan personal maupun pekerjaan.",
        [("Format", "Sesi tatap muka atau online, ± 60–120 menit"), ("Metode", "Drawing, coloring, collage, journaling, dengan guided reflection dan psikoedukasi"),
         ("Fasilitator", "Psikolog dengan kompetensi Art Therapy Practitioner")], "MAFhwM2Ho_g")
service("p42_temankecil", "Pengalaman &middot; Teman Kecil", "Teman Kecil:<br>Growing Together",
        "Kegiatan berbasis psikologi perkembangan anak yang mendorong komunikasi, kreativitas, kolaborasi, dan kedekatan anak dengan orang tua.",
        [("Bermain bermakna", "Aktivitas interaktif sesuai tahap perkembangan anak"), ("Koneksi keluarga", "Anak dan orang tua bekerja sama dan membangun komunikasi positif"),
         ("Dirancang khusus", "Tema menyesuaikan kebutuhan perusahaan, usia peserta, dan lokasi")], "MAHZ7yuLEw4", size=60,
        extra=f'<div class="sticker" style="left:1010px;top:150px;width:210px;height:210px;font-size:22px;line-height:1.2;transform:rotate(-8deg)">Lebih dari<br>sekadar acara<br>anak</div>')
service("p45_hr", "Konsultasi &middot; Teman Tumbuh", "HR Advisory",
        "Pendampingan HR menyeluruh untuk membangun sistem dan praktik pengelolaan SDM yang terstruktur dan sesuai kebutuhan bisnis.",
        [("Tahapan", "HR Diagnostic → HR Analysis → HR Design → Implementation"),
         ("Cakupan", "Struktur organisasi, analisis jabatan, rekrutmen, manajemen kinerja, pelatihan, keterlibatan karyawan"),
         ("Bentuk", "Konsultasi, asesmen, workshop, atau pendampingan proyek"), ("Luaran", "Rekomendasi dan action plan sesuai kondisi organisasi")], "MAHWyKAhxtU")

# ---------------------------------------------------------------- p33 webinar
WB = [("Q1", "Kenali tanda burnout sejak dini", "Stres sering muncul sebagai mudah marah, sulit tidur, atau keluhan fisik. Peserta belajar mengenali tanda burnout pada diri dan rekan, serta langkah awal mengatasinya."),
      ("Q2", "Komunikasi asertif di tengah tekanan kerja", "Menyampaikan pendapat dengan jelas tanpa memendam atau meledak, lewat teknik praktis dan role-play kasus kantor."),
      ("Q3", "Jauh dari rumah, tetap terhubung", "Mutasi bisa memunculkan kesepian dan ketegangan hubungan. Strategi beradaptasi dan menjaga kedekatan dengan keluarga meski berjauhan."),
      ("Q4", "Menutup tahun dengan refleksi", "Di puncak beban kerja akhir tahun, peserta belajar mengelola energi lewat tidur, istirahat, dan kebiasaan sehat yang realistis.")]
wc = ""
for k, (q, t, d) in enumerate(WB):
    x, y = 108 + (k % 2) * 860, 400 + (k // 2) * 300
    wc += f"""
<div class="card" style="left:{x}px;top:{y}px;width:830px;height:275px;padding:30px 36px 30px 150px;background:{(CREAM, SAND2, SAND2, CREAM)[k]}">
  <div style="position:absolute;left:30px;top:30px;width:94px;height:94px;border-radius:50%;background:{NAVY};color:{SAND2};display:flex;align-items:center;
    justify-content:center;font-weight:900;font-size:34px">{q}</div>
  <div style="font-size:31px;font-weight:800;color:{NAVY};line-height:1.15">{t}</div>
  <div style="font-size:21px;line-height:1.5;color:{MID};margin-top:10px">{d}</div></div>"""
HTML["p33_webinar"] = page(f"""
{head("Pembelajaran &middot; Webinar", "Pilihan topik webinar dan seminar", size=70)}
{wc}
<div class="abs" style="left:108px;top:1012px;font-size:19px;font-weight:300;opacity:.85">Topik bisa dipilih kapan pun. Label Q1–Q4 hanya usulan jadwal.</div>""")

# ---------------------------------------------------------------- p46 linimasa kerja
TL = [("Minggu 1", ["Penyelarasan kebutuhan, penyusunan instrumen survei dan FGD", "Rapat bersama tim klien: review instrumen dan panduan FGD"]),
      ("Minggu 2", ["Briefing teknis fasilitator", "Tautan survei dibagikan ke peserta"]),
      ("Minggu 3", ["FGD bersama unit atau wilayah terpilih", "Olah data"]),
      ("Minggu 4", ["Penyusunan laporan dan bahan paparan", "Paparan hasil kepada manajemen"])]
CLIENT = {"Rapat bersama tim klien: review instrumen dan panduan FGD", "FGD bersama unit atau wilayah terpilih", "Paparan hasil kepada manajemen"}
tl = (f'<svg class="abs" style="left:0;top:0" width="1920" height="1080"><path d="M150 452 H1770" fill="none" stroke="{SAND2}" stroke-width="6" '
      f'stroke-dasharray="4 20" stroke-linecap="round" opacity=".8"/></svg>')
for k, (w, acts) in enumerate(TL):
    x = 108 + k * 432
    items = "".join(f'<div style="padding:18px 22px;border-radius:20px;margin-bottom:16px;background:{SAND2 if a in CLIENT else CREAM};color:{INK};font-size:22px;line-height:1.4;'
                    f'box-shadow:0 14px 30px rgba(6,28,48,.3)">{"<div class='lab' style='color:" + MID + ";font-size:13px;margin-bottom:4px'>Bersama tim klien</div>" if a in CLIENT else ""}{a}</div>'
                    for a in acts)
    tl += f"""
<div class="abs" style="left:{x}px;top:420px;width:400px">
  <div style="display:inline-block;padding:12px 26px;border-radius:999px;background:{NAVY};border:3px solid {SAND2};color:{SAND2};font-weight:800;font-size:26px">{w}</div>
  <div style="margin-top:34px">{items}</div></div>"""
HTML["p46_linimasa"] = page(f"""
{head("Konsultasi &middot; Evaluasi program", "Linimasa kerja 4 minggu", size=72)}
{tl}
<div class="abs" style="left:108px;top:1000px;display:flex;gap:12px;align-items:center;font-size:20px;font-weight:300">
  <span style="width:22px;height:22px;border-radius:6px;background:{SAND2}"></span>Kegiatan bersama tim klien</div>""")

# ---------------------------------------------------------------- p47 hasil yang diterima
HS = [("doc", "Laporan survei dan FGD", "Temuan dan rekomendasi"), ("search", "Instrumen dan panduan FGD", "Siap dipakai ulang oleh tim klien"),
      ("chart", "Olah data per unit", "Per unit atau wilayah"), ("check", "Evaluasi program", "Program yang sedang berjalan"),
      ("map", "Rekomendasi strategis", "Umum dan per program"), ("star", "Masukan pakar", "Dari psikolog pembina Teman Journey")]
hc = ""
for k, (ic, t, d) in enumerate(HS):
    x, y = 108 + (k % 3) * 580, 420 + (k // 3) * 300
    hc += f"""
<div class="card" style="left:{x}px;top:{y}px;width:550px;height:270px;padding:34px 38px;background:{(CREAM, SAND2)[(k + k // 3) % 2]}">
  <div style="display:flex;justify-content:space-between;align-items:center">{icon(ic, 54, NAVY)}<span style="font-size:44px;font-weight:900;color:{NAVY};opacity:.18">0{k+1}</span></div>
  <div style="font-size:32px;font-weight:800;color:{NAVY};margin-top:16px;line-height:1.15">{t}</div>
  <div style="font-size:22px;color:{MID};margin-top:8px">{d}</div></div>"""
HTML["p47_hasil"] = page(f"""
{head("Konsultasi &middot; Luaran", "Hasil yang diterima", size=76)}
{hc}""")

# ---------------------------------------------------------------- team and partner backgrounds (photos stay Canva elements)
HTML["bg_pembina"] = page(f"""
<div class="tag" style="top:40px;padding-left:72px">Tim Teman Journey</div>
<div class="abs h" style="left:620px;top:44px;font-size:64px">Psikolog pembina</div>""")
HTML["bg_tim"] = page("")
HTML["bg_mitra"] = page(f'<div class="tag" style="top:80px;padding-left:72px">Dipercaya oleh</div>')

# ---------------------------------------------------------------- Investasi catalog (B11/B12) on p52
CT = [("MHCU Skrining", "DASS-21 online, ditinjau psikolog, laporan individu dalam 48 jam", "per orang"),
      ("MHCU Flash", "5 instrumen klinis, laporan personal, konseling 30 menit", "per orang"),
      ("MHCU Deep", "5 instrumen klinis, laporan personal, konseling 60 menit", "per orang"),
      ("Paket konseling 3 bulan", "Jeda, Tumbuh, atau Seperjalanan: 15, 24, atau 36 sesi online", "per paket"),
      ("EAP Korporat", "10 sesi per bulan, MHCU 2 kali setahun, webinar tiap kuartal", "per bulan"),
      ("Pendampingan pemetaan talenta", "Peta talenta, talent box, dan talent analytics, hingga 300 karyawan", "per program"),
      ("Tes asesmen", "BFI, DISC, gaya kepemimpinan, laporan per peserta", "per peserta per tes"),
      ("Fit and Proper Test", "Rubrik, LGD, wawancara psikolog, laporan per kandidat", "per 6 kandidat"),
      ("Workshop dan webinar", "90–120 menit, dipandu psikolog", "per sesi")]
trs = "".join(f"<tr><td><b>{a}</b></td><td>{b}</td><td>{c}</td><td style='font-weight:700;color:{NAVY}'>Rp •••</td></tr>" for a, b, c in CT)
HTML["p52_investasi"] = page(f"""
{head("Investasi", "Ringkasan investasi", size=70)}
<div class="abs" style="left:108px;top:375px;width:1704px">
  <table class="t" style="font-size:20px"><tr><th style="width:390px">Layanan</th><th>Isi</th><th style="width:250px">Satuan</th><th style="width:170px">Harga</th></tr>{trs}</table></div>
<div class="abs" style="left:108px;top:1010px;font-size:19px;font-weight:300;opacity:.85">Harga tidak dikenai PPN. Harga final mengikuti jumlah peserta yang dikonfirmasi, paling lambat H-3 sebelum kegiatan.</div>
""")

# ---------------------------------------------------------------- Pilot (B8) on p53
PL = [("chart", "Snapshot burnout", "untuk satu unit kerja, sampai 50 karyawan",
       "Karyawan mengisi kuesioner kelelahan kerja secara online. HC menerima laporan agregat dan paparan online 1 jam dari psikolog, tanpa membuka data individu.",
       "Rp ••• / unit kerja"),
      ("heart", "MHCU Flash untuk tim HC", "untuk 5 orang tim HC",
       "Pemeriksaan kesehatan mental lengkap dengan konseling 30 menit, agar tim HC merasakan sendiri layanan yang nanti diterima karyawan.",
       "Rp ••• / orang")]
pc = "".join(f"""
<div class="card" style="left:{108 + k * 580}px;top:{420 + k * 24}px;width:550px;height:560px;padding:40px 40px;background:{(CREAM, SAND2)[k]};transform:rotate({(-1.2, 1)[k]}deg)">
  {icon(ic, 60, NAVY)}
  <div style="font-size:38px;font-weight:800;color:{NAVY};margin-top:16px;line-height:1.1">{t}</div>
  <div style="font-size:21px;font-weight:600;color:{MID};margin-top:6px">{s}</div>
  <div style="font-size:22px;line-height:1.55;color:{INK};margin-top:16px">{d}</div>
  <div style="position:absolute;left:40px;bottom:36px"><span class="pill" style="background:{NAVY};color:{SAND2};font-size:22px">{p}</span></div></div>"""
             for k, (ic, t, s, d, p) in enumerate(PL))
HTML["p53_pilot"] = page(f"""
{head("Layanan pilot", "Coba dulu dalam skala kecil", size=76, sub="Sebelum memutuskan program penuh, organisasi dapat mencoba layanan kami.")}
{pc}
<div class="card" style="left:1290px;top:420px;width:520px;height:560px;padding:44px 44px;background:linear-gradient(160deg,#0b3150,{NAVY});color:#fff;border:4px solid {SAND2}">
  <div class="lab" style="color:{SAND2}">Mengapa pilot</div>
  <div style="font-size:25px;line-height:1.55;margin-top:14px;font-weight:300">HC dapat memilih salah satu atau keduanya. Hasil pilot menjadi bahan untuk menilai kualitas tim kami sebelum program penuh dimulai.</div>
  <div style="position:absolute;left:44px;bottom:44px"><div class="lab" style="color:{SAND2}">Bila keduanya diambil</div>
  <div class="h" style="font-size:64px;color:{SAND2};margin-top:6px">Rp •••</div></div></div>
""")

# ---------------------------------------------------------------- Ketentuan + Langkah berikutnya (A8, B9) on p54
LS = [("Minggu ini", "Diskusi 30 menit dengan tim HC untuk memilih layanan dan pilot."), ("Minggu 2", "Proposal final dan penandatanganan SPK."),
      ("Minggu 3", "Kick-off dan penyelarasan kebutuhan bersama tim klien."), ("Setelah program", "Laporan dan paparan hasil kepada manajemen.")]
ls = "".join(f"""
<div style="display:flex;gap:24px;margin-bottom:26px">
  <div style="width:64px;height:64px;border-radius:50%;background:{SAND2};color:{NAVY};display:flex;align-items:center;justify-content:center;font-weight:900;font-size:30px;flex-shrink:0;
    box-shadow:0 10px 24px rgba(0,0,0,.3)">{k+1}</div>
  <div><div style="font-size:28px;font-weight:800">{t}</div><div style="font-size:22px;font-weight:300;line-height:1.45;margin-top:4px">{d}</div></div></div>"""
             for k, (t, d) in enumerate(LS))
KT2 = [("card", "Harga dan pajak", "Berlaku untuk wilayah Jakarta, tidak dikenai PPN karena Teman Journey bukan Pengusaha Kena Pajak (PKP)."),
       ("pin", "Di luar Jakarta", "Transportasi, akomodasi, dan uang harian ditagih sesuai biaya aktual."),
       ("cal", "Pembayaran", "Sesuai termin yang disepakati dalam SPK."),
       ("lock", "Kerahasiaan data", "Mengikuti Kode Etik Psikologi Indonesia (HIMPSI) dan UU No. 27 Tahun 2022 tentang Pelindungan Data Pribadi."),
       ("clock", "Masa berlaku", "Penawaran berlaku 30 hari sejak dokumen diterima.")]
kt = "".join(f'<div style="display:flex;gap:20px;padding:16px 0;border-top:2px solid rgba(16,74,112,.12)">{icon(ic, 40, NAVY)}'
             f'<div><div style="font-size:23px;font-weight:800;color:{NAVY}">{t}</div><div style="font-size:19px;line-height:1.45;color:{MID};margin-top:2px">{d}</div></div></div>'
             for ic, t, d in KT2)
HTML["p54_ketentuan"] = page(f"""
{head("Langkah berikutnya", "Mulai dari satu diskusi singkat", size=70)}
<div class="abs" style="left:108px;top:420px;width:760px">{ls}</div>
<div class="card" style="left:930px;top:395px;width:880px;height:640px;padding:24px 40px">
  <div class="lab" style="color:{MID};margin-bottom:6px">Ketentuan</div>{kt}</div>
""")

# ---------------------------------------------------------------- p55 legalitas
LG = [("Badan hukum", "PT Indo Medika Resolusi, berdiri September 2022"), ("Akta pendirian", "No. 484, notaris Dwi Suswanti, S.H., M.Kn."),
      ("Pengesahan Kemenkumham", "AHU-0067945.AH.01.01 Tahun 2022"), ("NIB", "0410220036364, perizinan berbasis risiko"),
      ("NPWP badan", "61.233.367.4-017.000")]
lg = "".join(f'<div style="display:flex;gap:20px;padding:20px 0;border-top:2px solid rgba(16,74,112,.12)"><span class="lab" style="color:{MID};width:260px;flex-shrink:0;padding-top:4px">{a}</span>'
             f'<span style="font-size:25px;font-weight:700;color:{INK}">{b}</span></div>' for a, b in LG)
HTML["p55_legal"] = page(f"""
{polaroid("p55_legal", "MAHXZt70yf4", 110, 220, 640, 760, -3, caption="Kantor Teman Journey, Tebet, Jakarta Selatan")}
<div class="tag" style="top:160px;left:820px;padding-left:60px">Legalitas</div>
<div class="abs h" style="left:880px;top:262px;font-size:68px;width:940px">Perizinan dan legalitas</div>
<div class="abs lead" style="left:880px;top:345px;width:900px;font-size:24px">Teman Journey berada di bawah naungan PT Indo Medika Resolusi.</div>
<div class="card" style="left:880px;top:430px;width:930px;padding:18px 40px 22px">{lg}</div>
""")

# ---------------------------------------------------------------- p56 penutup
HTML["p56_penutup"] = page(f"""
<div class="abs h" style="left:0;width:1920px;text-align:center;top:180px;font-size:150px;letter-spacing:-5px">Terima kasih</div>
<div class="abs" style="left:0;width:1920px;text-align:center;top:360px;font-size:32px;font-weight:300">Mari mulai dengan diskusi 30 menit bersama tim kami.</div>
<div class="abs" style="left:110px;top:700px;width:1700px;display:flex;justify-content:center;gap:22px;flex-wrap:wrap">
  {''.join(f'<span class="chip" style="font-size:25px;padding:14px 28px">{icon(ic, 30, SAND2)}{t}</span>' for ic, t in [("chat", "@temanjourney_id"), ("phone", "0812 8184 5723"), ("search", "www.temanjourney.id"), ("doc", "info@temanjourney.id")])}</div>
<div class="abs" style="left:0;width:1920px;text-align:center;top:880px;font-size:22px;font-weight:300;opacity:.85">Jl. Masjid An Nur No. 8, Menteng Dalam, Tebet, Jakarta Selatan 12870</div>
{squiggle(830, 440, 260)}""")

# ---------------------------------------------------------------- render
only = set(sys.argv[1:])
for name, html in HTML.items():
    if only and name not in only:
        continue
    hp = os.path.join(SRC, name + ".html")
    open(hp, "w").write(html)
    png = os.path.join(OUT, name + ".png")
    subprocess.run([CHROME, "--headless=new", "--disable-gpu", "--hide-scrollbars", "--force-device-scale-factor=1",
                    "--window-size=1920,1080", "--virtual-time-budget=4000", f"--screenshot={png}", "file://" + hp],
                   check=True, capture_output=True)
    print("rendered", name)
json.dump(SLOTS, open(os.path.join(OUT, "slots.json"), "w"), indent=1)
print("slots ->", sum(len(v) for v in SLOTS.values()))
