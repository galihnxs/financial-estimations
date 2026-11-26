"""Strategy deck (Bahasa Indonesia): what works and what does not on @temanjourney_id, Jul 2025 - Nov 2026.
Numbers come from content.py, organic.py, funnel.py and the keyword pass (keyword_drivers in content.py);
they are written here as constants so the deck can be rebuilt without the confidential files.
Run: python -I build_deck.py  ->  ../deck/TJ_Strategi_Konten_2027.pptx
No client names: B2B work is described by type only."""
import pathlib
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION

OUT = pathlib.Path(__file__).resolve().parents[1] / "deck" / "TJ_Strategi_Konten_2027.pptx"
HEAD, BODY = "Cambria", "Calibri"
TERRA, DEEP, MID, LIGHT = "9B3809", "542115", "A04530", "CD5D44"
CREAM, CREAM_L, CREAM_D = "E8D4AC", "F6E3B6", "B3A37C"
BLUE, BLUE_D, BLUE_L = "5A6D93", "475571", "7E94C0"
INK, MUTED, WHITE, PAPER = "2B1A14", "6B5A50", "FFFFFF", "FFFFFF"
rgb = lambda h: RGBColor.from_string(h)

prs = Presentation(); prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BLANK = prs.slide_layouts[6]

def slide(bg=PAPER):
    s = prs.slides.add_slide(BLANK)
    s.background.fill.solid(); s.background.fill.fore_color.rgb = rgb(bg)
    return s

def box(s, x, y, w, h, fill, shape=MSO_SHAPE.ROUNDED_RECTANGLE, line=None, name=None):
    b = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    b.fill.solid(); b.fill.fore_color.rgb = rgb(fill)
    if line: b.line.color.rgb = rgb(line); b.line.width = Pt(1)
    else: b.line.fill.background()
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE: b.adjustments[0] = 0.08
    b.shadow.inherit = False
    if name: b.name = name
    return b

def text(s, x, y, w, h, runs, size=16, color=INK, font=BODY, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
         italic=False, space=6):
    """runs: str, or list of paragraphs; a paragraph is a str or a list of (text, {opts})."""
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); tf = tb.text_frame
    tf.word_wrap = True; tf.vertical_anchor = anchor
    for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"): setattr(tf, m, 0)
    paras = runs if isinstance(runs, list) else [runs]
    for i, p in enumerate(paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = align; para.space_after = Pt(space)
        for t, o in ([(p, {})] if isinstance(p, str) else p):
            r = para.add_run(); r.text = t; f = r.font
            f.name = o.get("font", font); f.size = Pt(o.get("size", size)); f.bold = o.get("bold", bold)
            f.italic = o.get("italic", italic); f.color.rgb = rgb(o.get("color", color))
    return tb

def title(s, t, sub=None, color=DEEP):
    text(s, 0.6, 0.4, 12.1, 0.7, t, size=26 if len(t) <= 62 else 24, color=color, font=HEAD, bold=True)
    if sub: text(s, 0.6, 1.08, 12.1, 0.6, sub, size=14, color=MUTED)

def source(s, t, color=MUTED):
    text(s, 0.6, 6.95, 10.5, 0.35, t, size=10, color=color)

def pill(s, x, y, label, fill, color=WHITE, w=None):
    w = w or 0.16 + 0.095 * len(label)
    b = box(s, x, y, w, 0.32, fill); b.adjustments[0] = 0.5
    tf = b.text_frame; tf.margin_left = tf.margin_right = Inches(0.05); tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; r = p.add_run(); r.text = label
    r.font.size = Pt(11); r.font.bold = True; r.font.color.rgb = rgb(color); r.font.name = BODY
    return w

def conf(s, x, y, strong):
    return pill(s, x, y, "BUKTI KUAT" if strong else "INDIKASI", BLUE if strong else CREAM_D, WHITE if strong else INK)

def notes(s, t): s.notes_slide.notes_text_frame.text = t

def num(s, x, y, w, big, label, color=TERRA, size=44, lsize=14, lcolor=MUTED):
    text(s, x, y, w, 0.8, big, size=size, color=color, font=HEAD, bold=True)
    text(s, x, y + 0.85, w, 0.9, label, size=lsize, color=lcolor)

def example(s, x, y, w, h, works, fmt, caption, stats, why, rate):
    """A post example card: works=True -> 'JALAN', False -> 'TIDAK JALAN'. rate = follows per 1k reach."""
    box(s, x, y, w, h, CREAM_L if works else "F3E6E1")
    pill(s, x + 0.25, y + 0.22, "BERHASIL" if works else "KURANG BERHASIL", BLUE if works else TERRA)
    text(s, x + 0.25, y + 0.66, w - 0.5, 0.3, fmt, size=12, color=MUTED)
    text(s, x + 0.25, y + 1.0, w - 0.5, 1.3, [[("\u201c" + caption + "\u201d", {"italic": True})]], size=17, color=INK, font=HEAD)
    col = BLUE_D if works else MID
    text(s, x + 0.25, y + h - 2.35, w - 0.5, 0.75, rate, size=40, color=col, font=HEAD, bold=True)
    text(s, x + 0.25, y + h - 1.6, w - 0.5, 0.3, "follow per 1.000 jangkauan", size=12, color=col)
    text(s, x + 0.25, y + h - 1.2, w - 0.5, 0.3, stats, size=13, color=INK, bold=True)
    text(s, x + 0.25, y + h - 0.85, w - 0.5, 0.7, why, size=12, color=MUTED)

def bar(s, x, y, w, h, cats, vals, colors, fmt='0.0', title_txt=None, maxv=None):
    cd = CategoryChartData(); cd.categories = cats; cd.add_series("v", vals)
    gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(x), Inches(y), Inches(w), Inches(h), cd); c = gf.chart
    c.has_legend = False; c.font.size = Pt(12); c.font.name = BODY; c.font.color.rgb = rgb(INK)
    if title_txt:
        c.has_title = True; c.chart_title.text_frame.text = title_txt
        r = c.chart_title.text_frame.paragraphs[0].runs[0]; r.font.size = Pt(13); r.font.bold = True; r.font.color.rgb = rgb(MUTED)
    else: c.has_title = False
    ca = c.category_axis; ca.reverse_order = True; ca.format.line.color.rgb = rgb(CREAM_D); ca.has_major_gridlines = False
    va = c.value_axis; va.visible = False; va.has_major_gridlines = False; va.minimum_scale = 0
    if maxv: va.maximum_scale = maxv
    pl = c.plots[0]; pl.gap_width = 45; pl.has_data_labels = True
    dl = pl.data_labels; dl.number_format = fmt; dl.number_format_is_linked = False; dl.position = XL_LABEL_POSITION.OUTSIDE_END
    dl.font.size = Pt(12); dl.font.bold = True; dl.font.color.rgb = rgb(INK)
    for i, col in enumerate(colors):
        pt = pl.series[0].points[i]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(col)
    return c

CHARTS = OUT.parent / "charts"
def img(s, name, x, y, w, h):
    """A chart drawn by deck_charts.py, placed at the size it was drawn for."""
    pic = s.shapes.add_picture(str(CHARTS / f"{name}.png"), Inches(x), Inches(y), Inches(w), Inches(h)); pic.name = name
    return pic

def divider(no, t, sub):
    s = slide(DEEP)
    text(s, 0.9, 2.3, 2, 1.2, no, size=72, color=LIGHT, font=HEAD, bold=True)
    text(s, 0.9, 3.55, 11.5, 1, t, size=40 if len(t) <= 32 else 34, color=WHITE, font=HEAD, bold=True)
    text(s, 0.9, 4.5, 11, 0.8, sub, size=18, color=CREAM)
    return s

# ---------------------------------------------------------------- 1 Cover
s = slide(DEEP)
text(s, 0.9, 0.8, 8, 0.4, "TEMAN JOURNEY  ·  STRATEGI INSTAGRAM 2027", size=14, color=CREAM, bold=True)
text(s, 0.9, 1.75, 11.5, 2.2, "Konten seperti apa yang paling banyak mendatangkan follower baru dan calon klien konseling lewat chat?", size=36, color=WHITE, font=HEAD, bold=True)
text(s, 0.9, 4.2, 11, 1.0, "Disusun dari 260 post, 724 stories, 775 DM, 180 chat di rekap leads, 69 layanan terpesan, dan Rp10,45 juta biaya iklan (Juli 2025 sampai November 2026)",
     size=20, color=CREAM)
text(s, 0.9, 6.3, 8, 0.4, "Dokumen internal  ·  25 November 2026", size=12, color=CREAM_D)
notes(s, "Deck ini dipakai untuk menyepakati konten yang kita lanjutkan dan yang kita hentikan, termasuk ke mana anggaran boost diarahkan di 2027. "
         "Pembahasannya dimulai dari rekap tahunan, lalu progres per semester, kemudian pelajaran per tipe konten. "
         "Layanan terpesan adalah gabungan 36 order Career Compass dari TJ (Januari sampai 17 Juni 2026) dan 33 pendaftaran konseling B2C (Januari sampai 25 November 2026), termasuk yang belum membayar. Dari 33 pendaftaran itu, 18 sesi sudah dibayar.")

# ---------------------------------------------------------------- 2 Summary
s = slide()
title(s, "Fokus 2027: konten organik, iklan hemat di Q2, kawal chat sampai jadi klien",
      "Di 2026 follower datang dari konten organik, chat dari iklan, dan order asesmen dari event karier, tetapi tidak satu pun dari 10 klien berbayar Oktober sampai November datang dari Instagram")
items = [("1", "Perbanyak konten organik yang sudah terbukti",
          "52% follow di 2026 datang tanpa biaya iklan. Kita perbanyak reels karier dan burnout, lalu pantau save per 1.000 jangkauan."),
         ("2", "Hemat iklan di Q2 dan nilai iklan dari order",
          "Q2 2026 paling mahal (Rp44 ribu per chat) dan paling sepi, sedangkan Q1, Q3, dan Q4 berkisar Rp23 sampai 34 ribu per chat."),
         ("3", "Catat perjalanan chat sampai jadi klien berbayar",
          "279 calon klien lewat DM tidak tercatat di rekap leads, dan 0 dari 10 klien konseling Okt sampai Nov datang dari IG. Kita pasang kode kampanye di setiap link.")]
for i, (n, h, b) in enumerate(items):
    x = 0.6 + i * 4.1
    box(s, x, 1.85, 3.8, 4.4, CREAM_L)
    c = box(s, x + 0.3, 2.15, 0.7, 0.7, TERRA, shape=MSO_SHAPE.OVAL)
    text(s, x + 0.3, 2.15, 0.7, 0.7, n, size=24, color=WHITE, font=HEAD, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    text(s, x + 0.3, 3.0, 3.2, 1.1, h, size=20, color=DEEP, font=HEAD, bold=True)
    text(s, x + 0.3, 4.2, 3.2, 2.0, b, size=16, color=INK)
notes(s, "Kalau waktu rapat hanya 5 menit, cukup sampaikan tiga pesan ini. Tujuan 2027 adalah tumbuh jauh lebih baik dari 2026: follower datang dari konten organik, anggaran iklan tidak dipakai di kuartal yang terbukti paling mahal, dan setiap chat, baik DM maupun WhatsApp, dicatat sampai menjadi klien atau tidak. Anggaran iklan disiapkan sampai Rp20 juta, tetapi hanya naik di semester 2 bila perbaikan alur di Q1 terbukti menghasilkan klien berbayar. "
         "Target angkanya ada di slide terakhir sebelum lampiran.")


# ---------------------------------------------------------------- Funnel leak
s = slide()
title(s, "Kebocoran 2026 setelah chat: konseling belum dapat klien berbayar dari IG",
      "Instagram membawa sekitar 330 chat calon klien di 2026, tetapi 125 dari 194 penanya DM tidak membalas lagi setelah menerima link. Career Reading yang dipromosikan di IG justru membawa 20 dari 36 order asesmen")
stages = [("1,19 jt", "views 2026", "52% organik", BLUE),
          ("2.517", "follower yang bertahan", "bergabung 2026", BLUE),
          ("±330", "chat calon klien", "DM 279 + rekap 111, tanpa data ganda", BLUE),
          ("69", "layanan terpesan", "Career Compass 36 + konseling B2C 33", MID),
          ("SPLIT", "", "", TERRA)]
for i, (big, lab, sub_, col) in enumerate(stages):
    x = 0.6 + i * 2.48
    if big == "SPLIT":
        for j, (b2, l2, s2, c2, bg) in enumerate([("0 dari 10", "klien konseling dari IG", "Okt sampai Nov 2026", TERRA, "F3E6E1"),
                                                  ("20 dari 36", "order asesmen dari Career Reading", "Jan sampai Jun 2026", BLUE, CREAM_L)]):
            y0 = 1.95 + j * 1.35
            box(s, x, y0, 2.25, 1.25, bg)
            text(s, x + 0.1, y0 + 0.08, 2.05, 0.45, b2, size=22, color=c2, font=HEAD, bold=True, align=PP_ALIGN.CENTER)
            text(s, x + 0.1, y0 + 0.55, 2.05, 0.4, l2, size=11, color=INK, bold=True, align=PP_ALIGN.CENTER)
            text(s, x + 0.1, y0 + 0.9, 2.05, 0.3, s2, size=10, color=MUTED, align=PP_ALIGN.CENTER)
        continue
    box(s, x, 1.95, 2.25, 2.6, CREAM_L)
    text(s, x + 0.15, 2.25, 1.95, 0.7, big, size=30 if len(big) < 7 else 24, color=col, font=HEAD, bold=True, align=PP_ALIGN.CENTER)
    text(s, x + 0.15, 3.05, 1.95, 0.6, lab, size=13, color=INK, bold=True, align=PP_ALIGN.CENTER)
    text(s, x + 0.15, 3.65, 1.95, 0.4, sub_, size=11, color=MUTED, align=PP_ALIGN.CENTER)
    if i < 4: text(s, x + 2.24, 2.95, 0.25, 0.4, "›", size=26, color=CREAM_D, bold=True, align=PP_ALIGN.CENTER)
box(s, 0.6, 4.95, 5.9, 1.75, WHITE, line=CREAM)
text(s, 0.9, 5.08, 5.4, 1.55, [[("Yang sudah berjalan", {"bold": True, "color": DEEP, "size": 15})],
     "Career Reading membawa 20 dari 36 order Career Compass, dan iklan IG 9 lagi. Untuk konseling, 7 dari 10 klien berbayar Okt sampai Nov datang dari teman atau relasi. IG membawa 3 pendaftar, belum ada yang membayar."], size=13, space=4)
box(s, 6.85, 4.95, 5.9, 1.75, "F3E6E1")
text(s, 7.15, 5.08, 5.4, 1.55, [[("Perbaikan Januari", {"bold": True, "color": TERRA, "size": 15})],
     "Pasang kode kampanye di setiap link WhatsApp, lalu admin mencatat chat, formulir, dan sesi berbayar untuk setiap chat. Tanpa catatan itu, kita tidak bisa menilai iklan chat."], size=13, space=4)
source(s, "Sumber: ringkasan akun Meta Business Suite, unduhan data Instagram 24 dan 25 Nov 2026 (termasuk pesan), rekap leads 2026, tracker admin konseling Okt sampai Nov 2026, rekap order Coreitera Jan sampai Jun 2026. Periode tiap tahap berbeda.")
notes(s, "Sepanjang 2026 jangkauan dan follower sudah tumbuh, dan chat datang sepanjang tahun, sehingga kebocoran terbesar terjadi setelah chat masuk. "
         "Chat calon klien di 2026 sekitar 319 sampai 342 bila DM dan rekap leads dijumlah tanpa data ganda, tetapi dari 194 penanya DM yang menerima link, hanya 69 yang membalas lagi. "
         "Dari tracker Oktober sampai November belum ada klien konseling berbayar yang berasal dari Instagram. Ini berbeda dengan asesmen: event Career Reading yang dipromosikan di Instagram membawa 20 dari 36 order Career Compass Januari sampai Juni, dan iklan Career Compass membawa 9 lagi. Jadi yang bocor adalah jalur chat ke konseling, bukan Instagram secara umum. "
         "Kita belum tahu apakah chat itu memang tidak jadi klien atau hanya tidak tercatat, karena chat belum diberi kode kampanye. Itu sebabnya pencatatan menjadi langkah pertama di Januari.")

# --- DM funnel (dm_funnel.py, Instagram message download 25 Nov 2026; numbers below are its printed output)
def columns2(s, x, y, w, h, cats, series, colors, title_txt):
    cd = CategoryChartData(); cd.categories = cats
    for name, vals in series: cd.add_series(name, vals)
    c = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(x), Inches(y), Inches(w), Inches(h), cd).chart
    c.font.size = Pt(11); c.font.name = BODY; c.font.color.rgb = rgb(INK)
    c.has_title = True; c.chart_title.text_frame.text = title_txt
    r = c.chart_title.text_frame.paragraphs[0].runs[0]; r.font.size = Pt(13); r.font.bold = True; r.font.color.rgb = rgb(MUTED)
    c.has_legend = True; c.legend.include_in_layout = False; c.legend.font.size = Pt(11)
    from pptx.enum.chart import XL_LEGEND_POSITION; c.legend.position = XL_LEGEND_POSITION.TOP
    ca = c.category_axis; ca.format.line.color.rgb = rgb(CREAM_D); ca.has_major_gridlines = False
    va = c.value_axis; va.has_major_gridlines = True; va.major_gridlines.format.line.color.rgb = rgb("EFE6DD")
    va.format.line.fill.background(); va.tick_labels.font.size = Pt(10); va.tick_labels.font.color.rgb = rgb(MUTED)
    pl = c.plots[0]; pl.gap_width = 60; pl.overlap = -10
    for ser, col in zip(pl.series, colors): ser.format.fill.solid(); ser.format.fill.fore_color.rgb = rgb(col)
    return c

s = slide()
title(s, "DM 2026 memuat 279 calon klien, 2,5x lebih banyak dari chat yang tercatat",
      "775 orang mengirim DM pertama di 2026 dan 279 di antaranya menanyakan layanan, sedangkan rekap leads hanya mencatat 111 chat Instagram. Admin biasanya membalas dalam 10 menit, tetapi 125 dari 194 orang tidak membalas lagi setelah menerima link")
columns2(s, 0.6, 1.8, 6.3, 3.0, ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov"],
         [("Calon klien lewat DM", [65, 59, 28, 17, 10, 8, 43, 9, 20, 18, 2]), ("Chat IG di rekap leads", [7, 5, 6, 5, 0, 2, 1, 18, 16, 36, 15])],
         [TERRA, BLUE], "Calon klien per bulan")
bar(s, 7.2, 1.8, 5.55, 3.0, ["Pesan masuk", "Dibalas admin", "Dapat harga atau info", "Dapat link WA atau daftar", "Membalas setelah link"],
    [279, 272, 194, 194, 69], [TERRA, LIGHT, LIGHT, LIGHT, MID], fmt='0', title_txt="Calon klien DM 2026 per tahap", maxv=330)
cards = [("322", "DM pertama 2026 datang dari pelamar",
          "Pelamar volunteer dan psikolog lebih banyak daripada calon klien. Kita hitung terpisah supaya biaya per chat klien tidak tercampur.", DEEP),
         ("28% vs 46%", "membalas lagi bila balasan pertama memuat link, dibanding tanpa link",
          "Pola ini terlihat di semua produk, tetapi masih sinyal awal yang perlu diuji. Tanyakan kebutuhan calon klien dulu, lalu kirim link di pesan kedua.", MID),
         ("39 dari 119", "percakapan menanyakan harga",
          "Pertanyaan berikutnya yang paling sering adalah jadwal (16) dan isi layanan (13). Jawab ketiganya di template pertama sebelum ditanya.", BLUE_D)]
for i, (big, lab, body, col) in enumerate(cards):
    x = 0.6 + i * 4.12
    box(s, x, 4.95, 3.92, 1.85, CREAM_L if i != 1 else "F3E6E1")
    text(s, x + 0.22, 5.03, 3.5, 0.5, big, size=24, color=col, font=HEAD, bold=True)
    text(s, x + 0.22, 5.52, 3.5, 0.4, lab, size=11.5, color=INK, bold=True)
    text(s, x + 0.22, 5.98, 3.5, 0.8, body, size=10.5, color=MUTED)
source(s, "DM: unduhan pesan Instagram 25 Nov 2026 (1 Jan sampai 20 Nov), dikelompokkan dari isi tiga hari pertama percakapan. Calon klien = bertanya konseling, asesmen, atau event. Skrip: dm_funnel.py.")
notes(s, "Selama ini kita menghitung chat dari rekap leads, padahal sebagian besar calon klien di Januari sampai Juli tidak pernah masuk rekap. "
         "Dari unduhan pesan Instagram, 775 orang mengirim DM pertama di 2026. Sebanyak 322 adalah pelamar volunteer atau psikolog, 279 menanyakan layanan, dan sisanya kirim konten, kerja sama, atau lainnya. "
         "Sejak Agustus polanya berbalik, karena iklan wajah psikolog membawa orang langsung ke WhatsApp sehingga rekap leads lebih tinggi daripada DM. Dua sumber ini perlu dijumlah supaya total chat benar. "
         "Admin kita sudah cepat, karena separuh balasan pertama datang dalam 10 menit setelah pesan masuk dan 272 dari 279 calon klien dibalas. "
         "Kebocorannya ada di tahap sesudahnya: dari 194 orang yang menerima link WhatsApp, bit.ly, atau loket, 125 tidak membalas lagi. "
         "Pada 202 percakapan iklan yang hanya berisi pesan otomatis dari pengunjung, balasan pertama yang langsung memuat link dibalas lagi oleh 28% orang, sedangkan tanpa link angkanya 46%. "
         "Setelah produk dan kuartal disamakan, selisihnya masih searah tetapi belum lolos uji (p 0,13), jadi ini kita uji di Januari. "
         "Nama di DM cocok dengan 8 pembeli order Coreitera atau klien konseling, 0 sampai 8 hari setelah DM. Angka ini batas bawah karena rekap order hanya sampai Juni dan nama panggilan tidak tertangkap.")

# ---------------------------------------------------------------- Section 1: YoY
divider("01", "Apakah akun kita tumbuh di 2026?", "Ya, dan pertumbuhannya datang dari konten organik. Data 2025 baru mulai Juli dan tanpa iklan, jadi yang dibandingkan adalah rata-rata")

s = slide()
title(s, "Views organik naik 4x tanpa biaya iklan, sedangkan iklan menambah volume",
      "Dibandingkan 2025 (Juli sampai Desember, tanpa iklan), iklan di 2026 membawa 48% views, tetapi follow per views dari iklan jauh di bawah organik")
stats = [("149rb → 610rb", "Views organik setahun naik sekitar 4x,\ntanpa tambahan biaya iklan."),
         ("±600 → ±1.200", "Jangkauan organik per post naik dua kali lipat.\nPost biasa kini menjangkau sekitar 1.200 orang."),
         ("±2 → ±4", "Follow per 1.000 jangkauan naik dua kali lipat.\nLebih banyak orang follow setelah melihat konten."),
         ("Rp0 → Rp10,45jt", "Iklan membawa 48% views 2026 (576 ribu),\ntetapi follow-nya jauh di bawah organik.")]
for i, (big, lab) in enumerate(stats):
    x = 0.6 + (i % 2) * 6.15; y = 1.95 + (i // 2) * 2.3
    box(s, x, y, 5.9, 2.0, CREAM_L)
    num(s, x + 0.35, y + 0.25, 5.3, big, lab, size=36, lsize=14)
text(s, 0.6, 6.5, 12, 0.4, [[("Follower hari ini: 3.843.  ", {"bold": True, "color": DEEP}),
                             ("Yang masih follow dan bergabung di 2026: 2.517 orang; di 2025: 1.280 orang (1.116 dari lonjakan Apr sampai Jun 2025).", {})]],
     size=14, color=INK)
source(s, "Sumber: ringkasan akun Meta Business Suite 2025 & 2026; ekspor post; unduhan data Instagram 24 Nov 2026.")
notes(s, "Jangkauan dan konversi organik membaik tanpa tambahan biaya iklan. Iklan memang menambah views, tetapi views berbayar mendatangkan follow jauh lebih sedikit daripada views organik.")

# ---------------------------------------------------------------- Section 2: Semester
divider("02", "Semester mana yang paling efisien?", "S2 2026: belanja iklan turun hampir separuh, follower tetap naik, dan biaya per chat turun")

s = slide()
title(s, "Di S2 2026 iklan dipangkas, tetapi follower naik dan biaya per chat turun",
      "Belanja iklan turun dari Rp6,74 juta ke Rp3,71 juta, sementara follow dari post naik dari 864 ke 1.019. Chat calon klien turun dari 187 ke 132 sampai 154, tetapi biayanya per chat ikut turun")
rows = [("", "S2 2025", "S1 2026", "S2 2026"),
        ("Jumlah post", "59", "113", "88"),
        ("Porsi reels", "31%", "17%", "27%"),
        ("Median jangkauan organik per post", "546", "397", "867"),
        ("Follow dari post", "69", "864", "1.019"),
        ("  … dari post organik", "100%", "37%", "65%"),
        ("Follow per 1.000 jangkauan organik", "1,9", "3,5", "6,4"),
        ("Belanja iklan", "Rp0", "Rp6,74jt", "Rp3,71jt"),
        ("Biaya iklan per follower yang bertahan", "–", "Rp6.200", "Rp2.600"),
        ("Chat calon klien (DM + rekap)", "belum ada data", "187", "132 sampai 154"),
        ("Biaya iklan per chat", "–", "Rp36rb", "Rp24 sampai 28rb")]
tbl = s.shapes.add_table(len(rows), 4, Inches(0.6), Inches(1.85), Inches(8.4), Inches(4.8)).table
for j, wd in enumerate([3.9, 1.5, 1.5, 1.5]): tbl.columns[j].width = Inches(wd)
for i, r in enumerate(rows):
    for j, v in enumerate(r):
        cell = tbl.cell(i, j); cell.fill.solid()
        cell.fill.fore_color.rgb = rgb(DEEP if i == 0 else (CREAM_L if j == 3 else (WHITE if i % 2 else "FBF3E4")))
        cell.margin_left = cell.margin_right = Inches(0.1); cell.margin_top = cell.margin_bottom = Inches(0.03)
        tf = cell.text_frame; tf.paragraphs[0].alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
        run = tf.paragraphs[0].add_run(); run.text = v; f = run.font; f.name = BODY; f.size = Pt(13)
        f.bold = i == 0 or j == 3; f.color.rgb = rgb(WHITE if i == 0 else (DEEP if j == 3 else INK))
box(s, 9.35, 1.85, 3.4, 4.8, CREAM_L)
text(s, 9.65, 2.1, 2.9, 4.4, [[("Reels naik lagi dan biaya per chat turun", {"bold": True, "color": DEEP, "size": 18, "font": HEAD})],
                             "Di S1 2026 iklan mulai berjalan dan post banyak, tetapi porsi reels turun ke 17%. Q2 menjadi kuartal terlemah.",
                             "Di S2 2026 porsi reels naik lagi, iklan dipangkas hampir separuh, dan follow per jangkauan organik hampir dua kali lipat.",
                             "Chat calon klien lebih sedikit, tetapi biaya per chat turun seperempat sampai sepertiga karena belanja turun lebih cepat."], size=14, space=10)
source(s, "Sumber: ekspor post, tagihan Meta Ads, rekap leads, unduhan data dan pesan Instagram. Chat S2 berupa rentang karena sebagian chat rekap mungkin juga masuk DM. Organik = bukan boost.")
notes(s, "Biaya per follower yang bertahan = belanja iklan semester / follower yang bergabung di semester itu dan masih follow pada 24 Nov. "
         "Ini batas atas karena sebagian follower datang dari konten organik.")

s = slide()
title(s, "Follower naik justru saat belanja iklan turun",
      "Sejak Juli 2026 jangkauan dan follow organik naik bersama, sedangkan belanja turun dari puncak Februari. Lonjakan Januari dan Agustus berasal dari boost dan satu post rekrutmen")
img(s, "c1_monthly", 0.6, 1.8, 12.1, 4.75)
source(s, "Per bulan, tiga panel dengan satu sumbu waktu. Organik = bukan boost. Belanja = tagihan iklan Meta (top-up tidak dihitung). Sumber: ekspor post, tagihan Meta Ads.")
notes(s, "Baca dari atas ke bawah: jangkauan organik per post naik sejak Juli 2026, follow dari post organik ikut naik, "
         "sementara belanja iklan turun dari puncaknya di Februari. Lonjakan Januari dan Agustus didorong boost dan satu post rekrutmen.")

s = slide()
title(s, "Konversi organik naik 3,4x, konversi boost tidak membaik",
      "Follow per 1.000 jangkauan organik naik dari 1,9 di S2 2025 ke 6,4 di S2 2026. Kenaikan ini datang dari kualitas konten, karena post yang di-boost tetap rendah")
img(s, "c2_semester", 0.6, 1.8, 6.4, 4.6)
box(s, 7.4, 1.9, 5.35, 2.1, CREAM_L)
num(s, 7.7, 2.1, 4.8, "3,4x", "follow per jangkauan organik di S2 2026 dibanding S2 2025")
box(s, 7.4, 4.25, 5.35, 2.1, CREAM_L)
num(s, 7.7, 4.45, 4.8, "2,5 → 2,6", "follow per 1.000 jangkauan pada post yang di-boost: tidak membaik", color=BLUE)
source(s, "Follow per 1.000 jangkauan, per semester. Sumber: ekspor post Meta Business Suite. Boost: gambar dari data unduhan Instagram, reels/carousel dari jangkauan ≥ 5.000.")
notes(s, "Kenaikan konversi datang dari konten organik yang makin baik. Boost menambah jangkauan, tetapi orang yang melihat iklan jarang follow.")


# ---------------------------------------------------------------- Seasonality and the 2027 budget calendar
s = slide()
title(s, "Q1 dan Q2 2026 menyerap 64% anggaran iklan, dan Q2 paling mahal per chat",
      "Setelah DM ikut dihitung, biaya per chat Rp34 ribu di Q1, Rp44 ribu di Q2, dan Rp23 sampai 29 ribu di Q3 dan Q4. Q2 adalah titik terendah untuk follower dan chat, saat jumlah post kita juga turun")
img(s, "c19_season", 0.6, 1.75, 7.7, 4.85)
qcards = [("Q1 2026 · BELANJA TERBESAR", TERRA, WHITE, "Rp5,2 jt (49% belanja)", "Rp34rb per chat · Rp6.300 per follower · 77 post"),
          ("Q2 · TITIK TERENDAH", DEEP, WHITE, "Rp1,6 jt (15%)", "Rp44rb per chat · Rp5.900 per follower · 36 post"),
          ("Q3 · EFISIEN", BLUE, WHITE, "Rp2,2 jt (21%)", "Rp25 sampai 28rb per chat · Rp2.500 per follower · 51 post"),
          ("Q4 OKT SAMPAI NOV · EFISIEN", BLUE, WHITE, "Rp1,5 jt (14%)", "Rp23 sampai 29rb per chat · Rp2.800 per follower · 37 post")]
for i, (tag, col, tcol, h, b) in enumerate(qcards):
    y = 1.8 + i * 1.23
    box(s, 8.55, y, 4.2, 1.1, CREAM_L)
    pill(s, 8.8, y + 0.12, tag, col, tcol)
    text(s, 8.8, y + 0.47, 3.8, 0.3, h, size=13, color=DEEP, bold=True)
    text(s, 8.8, y + 0.76, 3.8, 0.3, b, size=10.5, color=INK)
source(s, "Chat = calon klien lewat DM ditambah rekap leads, tanpa data ganda (dm_funnel.py). Biaya per follower = belanja iklan dibagi follower yang bertahan dan bergabung di kuartal itu (batas atas).")
notes(s, "Pola per kuartal ini nyata, tetapi baru terlihat selama satu tahun, jadi belum bisa disebut musiman dengan yakin. "
         "Q1 2026 memakai hampir separuh anggaran iklan setahun untuk boost post dan iklan click-to-message event Januari dan Februari. Dulu Q1 terlihat sangat mahal karena chat DM-nya tidak masuk rekap leads. Setelah DM dihitung, biayanya Rp34 ribu per chat, dan Januari juga membawa sebagian besar order Career Compass. "
         "Bulan termahal per chat adalah Maret (Rp59 ribu). "
         "Q2 adalah satu-satunya bagian yang tampak seperti pola musiman. Follower dan chat sama-sama turun setelah Lebaran, tetapi jumlah post juga turun ke 36 (April hanya 12 post), jadi sebagian penurunannya datang dari kita sendiri. "
         "Q3 dan Q4 paling murah per chat karena dua hal terjadi bersamaan: reels dan topik karier mulai rutin, dan iklan chat wajah psikolog mulai dipakai sejak Agustus. "
         "Karena itu kalender anggaran 2027 di slide berikutnya diperlakukan sebagai uji, dan aturannya ditinjau setiap akhir bulan.")

s = slide()
title(s, "Anggaran 2027: Q1 perbaiki alur, S2 naik hanya bila konversi terbukti",
      "Anggaran sampai Rp20 juta. Rp5 juta untuk Q1 dan Q2 sudah pasti, sedangkan Rp15 juta di S2 hanya dipakai bila gerbang akhir Maret lolos. Bila gagal, S2 tetap Rp1 juta per bulan")
cal = [("Q1 · Jan sampai Mar", "Rp3 jt", "porsi 15%\n2026: 49%", TERRA,
        "Resolusi awal tahun. Ramadan diperkirakan mulai sekitar 8 Feb 2027 dan Lebaran sekitar 10 Mar.",
        "Karier awal tahun dan lelah setelah libur. Konten Ramadan tanpa jualan.",
        "Rp1 juta per bulan untuk iklan chat dan boost reel yang lolos 48 jam. Fokusnya memperbaiki alur chat sampai bayar."),
       ("Q2 · Apr sampai Jun", "Rp2 jt", "porsi 10%\n2026: 15%", DEEP,
        "Setelah Lebaran banyak orang memikirkan pindah kerja. Musim ujian dan penjurusan.",
        "Pindah kerja dan penjurusan, plus Career Reading untuk order asesmen. Jaga minimal 3 post per minggu.",
        "Iklan seminimal mungkin. Waktu dan anggaran dipakai untuk memproduksi stok reels."),
       ("Q3 · Jul sampai Sep", "Rp7,5 jt", "porsi 37,5%\n2026: 21%", BLUE,
        "Tahun ajaran baru, lulusan baru mencari kerja.",
        "Reels karier dan bingung jurusan, perkenalan psikolog lewat iklan.",
        "Naik ke Rp2,5 juta per bulan hanya bila gerbang Maret lolos. Iklan chat 60%, boost reel 40%."),
       ("Q4 · Okt sampai Des", "Rp7,5 jt", "porsi 37,5%\n2026: 14%*", BLUE,
        "Akhir tahun: lelah kerja dan refleksi pencapaian.",
        "Burnout sebagai perasaan dan refleksi akhir tahun.",
        "Sama dengan Q3. Iklan chat dihentikan bila biaya per chat di atas Rp35 ribu.")]
for i, (q, big, was, col, moment, content_, money) in enumerate(cal):
    x = 0.6 + i * 3.08
    box(s, x, 1.85, 2.9, 4.35, CREAM_L)
    b = box(s, x, 1.85, 2.9, 1.3, col)
    text(s, x + 0.2, 1.93, 2.5, 0.35, q, size=13, color=WHITE, bold=True)
    text(s, x + 0.2, 2.25, 1.65, 0.8, big, size=26, color=WHITE, font=HEAD, bold=True)
    text(s, x + 1.85, 2.38, 1.0, 0.7, was, size=10.5, color=CREAM_L)
    text(s, x + 0.2, 3.3, 2.55, 2.85, [[("Momen  ", {"bold": True, "color": DEEP}), (moment, {})],
                                      [("Konten  ", {"bold": True, "color": DEEP}), (content_, {})],
                                      [("Anggaran  ", {"bold": True, "color": DEEP}), (money, {})]], size=11, color=INK, space=7)
box(s, 0.6, 6.32, 12.15, 0.5, "F3E6E1")
text(s, 0.85, 6.32, 11.7, 0.5, [[("Aturan bulanan  ", {"bold": True, "color": TERRA}),
     ("Anggaran hanya naik lewat gerbang akhir Maret. Bila biaya per chat di atas Rp35 ribu atau per follower di atas Rp3.000, iklan bulan itu dihentikan dan uangnya tidak dipakai.", {})]],
     size=12, color=INK, anchor=MSO_ANCHOR.MIDDLE)
source(s, "*Q4 2026 baru Oktober sampai November. Tanggal Ramadan dan Lebaran 2027 masih perkiraan. Porsi dihitung dari Rp20 juta (rencana A); rincian per kuartal menyusul.", color=MUTED)
notes(s, "Kalender ini menyiapkan anggaran sampai Rp20 juta, tetapi kenaikannya bersyarat. Q1 tetap di laju 2026, sekitar Rp1 juta per bulan, karena tiga bulan pertama dipakai untuk memperbaiki alur chat sampai bayar. "
         "Q2 dijaga kecil, karena di 2026 Q2 paling mahal per chat (Rp44 ribu) dan paling sedikit chat. "
         "Porsi Q1 turun dari 49% di 2026 menjadi 15%, karena menambah uang sebelum alur diperbaiki hanya memperbesar kebocoran. "
         "Ambang Rp35 ribu dipilih dekat dengan rata-rata 2026, yaitu sekitar Rp31 sampai 33 ribu per chat. "
         "Q2 tetap aktif secara organik, karena penurunan di Q2 2026 juga terjadi saat jumlah post turun, dan stok reels yang dibuat di Q2 dipakai di Q3 dan Q4. "
         "Bila gerbang akhir Maret gagal, total setahun hanya sekitar Rp11 juta, hampir sama dengan 2026, dan sisa Rp9 juta tidak dibelanjakan untuk iklan.")

# ---------------------------------------------------------------- Section 3: Content type
divider("03", "Konten apa yang membawa follow dan chat?", "Follow datang dari reels tentang karier dan burnout, chat datang dari topik harga diri & emosi dan dari iklan yang menawarkan layanan")

s = slide()
title(s, "Reels membawa 3,2x follow carousel, tetapi tidak menambah chat",
      "Selisih ini tetap ada meski jangkauannya setara. Separuh carousel dan gambar tunggal tidak membawa follow sama sekali, jadi jenis isi di dalam format itu yang menentukan")
img(s, "c3_format", 0.6, 1.8, 4.7, 4.4)
w = conf(s, 0.75, 6.35, True)
text(s, 0.85 + w, 6.38, 4.4 - w, 0.4, "selisih reels, meski jangkauannya setara", size=12, color=MUTED)
ROWS = [("REELS", TERRA, "9 dari 10", "reel teratas menampilkan orang yang bicara ke kamera",
         "Psikolog kita bicara ke kamera sejak detik pertama, satu pesan tentang karier atau burnout.",
         "Klip pinjaman, video suasana, atau suara yang baru mulai setelah 3 detik."),
        ("CAROUSEL", BLUE, "1,6", "median carousel yang mengajari (yang bertanya 1,3)",
         "Cover yang mengajari atau bertanya ke pembaca, misalnya \u201cApa yang ingin kamu bilang ke versi kecilmu dulu?\u201d (33,8).",
         "Carousel renungan dan jualan: median 0, dan 6 dari 10 tidak membawa follow."),
        ("GAMBAR TUNGGAL", CREAM_D, "11 dari 15", "gambar tunggal tanpa follow sama sekali",
         "Pakai untuk pengumuman, poster acara, dan rekrutmen. Follower baru lebih banyak datang dari reels dan carousel.",
         "Rata-rata tanpa satu post rekrutmen hanya 0,5. Kutipan renungan lebih baik dijadikan carousel.")]
for i, (fmt, fill, big, lab, win, lose) in enumerate(ROWS):
    y = 1.8 + i * 1.65
    box(s, 5.6, y, 7.15, 1.5, CREAM_L)
    pill(s, 5.8, y + 0.17, fmt, fill, color=INK if fill == CREAM_D else WHITE)
    text(s, 5.8, y + 0.55, 2.0, 0.5, big, size=24, color=BLUE_D if i < 2 else MID, font=HEAD, bold=True)
    text(s, 5.8, y + 1.0, 2.0, 0.45, lab, size=10, color=MUTED, space=0)
    text(s, 8.0, y + 0.17, 4.55, 0.75, [[("Yang berhasil  ", {"bold": True, "color": BLUE_D}), (win, {})]], size=11.5, color=INK, space=0)
    text(s, 8.0, y + 0.92, 4.55, 0.55, [[("Kurangi  ", {"bold": True, "color": MID}), (lose, {})]], size=11.5, color=INK, space=0)
source(s, "Kotak = separuh post di tengah, garis hitam = median. Post organik dengan jangkauan minimal 300. Pola reels dari analisis visual otomatis; pola carousel dari isi caption, karena gambar carousel belum bisa dikaitkan ke post-nya.")
notes(s, "Soal chat: carousel tampak membawa chat lebih tinggi karena ada carousel jualan yang di-boost, sedangkan carousel organik hanya 1,2x. "
         "Di slide ini rata-rata bisa menipu, karena sebagian besar carousel dan gambar tunggal mendapat 0 follow dan hanya beberapa post yang menarik rata-ratanya naik. Karena itu grafik memakai median. "
         "Rata-rata gambar tunggal sebelumnya tampak 6,5, tetapi hampir semuanya berasal dari satu post rekrutmen dengan 173 follow. Tanpa post itu rata-ratanya 0,5. "
         "Di reels, 9 dari 10 reel teratas menampilkan psikolog atau tamu kita yang bicara ke kamera sejak detik pertama. "
         "Di carousel, post yang mengajari punya median 1,6 dan yang bertanya ke pembaca 1,3 follow per 1.000 jangkauan, sedangkan carousel renungan dan jualan median 0. Topik terkuat di carousel adalah anak (10,8), burnout (7,8), dan perkenalan psikolog (6,2), angka ini dihitung dari total follow dibagi total jangkauan. "
         "Gambar tunggal sebaiknya dipakai untuk pengumuman, sedangkan pertumbuhan follower kita serahkan ke reels dan carousel. "
         "Kita sudah mencoba mencocokkan 155 gambar slide carousel ke post-nya lewat teks di gambar, tetapi hanya 9 carousel yang cocok dengan yakin. Analisis visual carousel perlu ekspor Meta yang lengkap atau file desain Canva. "
         "Usulannya minimal 2 reels per minggu, sedangkan carousel tetap dipakai untuk konten edukasi yang ingin disimpan pembaca. Saat ini reels baru 21% dari post 2026.")

s = slide()
title(s, "Burnout dan anak lebih sering membawa banyak follow, tetapi baru 12% post",
      "Satu dari tiga atau empat post burnout dan anak membawa minimal 5 follow per 1.000 jangkauan, sedangkan karier dan harga diri satu dari enam. Rata-rata keduanya ikut terangkat oleh satu post terbaik")
img(s, "c4_topics", 0.6, 1.8, 6.0, 4.85)
example(s, 6.85, 1.8, 2.85, 4.9, True, "Carousel · Nov 2026", "Apa yang ingin kamu bilang ke versi kecilmu dulu?",
        "947 jangkauan · 32 follow", "Topik anak + ajakan menulis.", "34")
example(s, 9.9, 1.8, 2.85, 4.9, False, "Gambar · Jan 2026", "D-5 at Blok M",
        "639 jangkauan · 0 follow", "Info acara hanya relevan untuk yang ikut.", "0")
source(s, "Setiap titik adalah satu post organik, dan kotak adalah separuh post yang di tengah. Angka kanan: follow per 1.000 jangkauan untuk semua post topik itu, lalu tanpa satu post terbaiknya. Topik anak baru 9 post, jadi perlu diuji lagi.")
notes(s, "Kita mengecek apakah keunggulan burnout dan anak hanya karena satu post yang meledak. Hasilnya campuran. Tanpa post terbaiknya, rata-rata anak turun dari 7,9 ke 3,4 dan burnout dari 7,0 ke 4,4, sedikit di bawah rata-rata akun 4,6. Namun post kuat di kedua topik ini lebih sering muncul: 3 dari 9 post anak dan 5 dari 21 post burnout membawa minimal 5 follow per 1.000 jangkauan, sedangkan di karier dan harga diri hanya sekitar satu dari enam. Model yang menyamakan format dan jangkauan masih menempatkan burnout di atas (2,4x tanpa post terbaiknya), tetapi anak turun dari 4,2x ke 2,0x dan tidak lagi signifikan. Jadi burnout bisa kita pegang, sedangkan anak masih topik uji, dan angka 7 sampai 8 jangan dijadikan target. "
         "Burnout dan anak hanya 12% post, padahal paling sering membawa banyak follow. Harga diri & emosi mengisi 36% post dan follow-nya rata-rata, tetapi setelah DM ikut dihitung topik inilah yang paling konsisten membawa chat (2,0x saat iklan disamakan). "
         "Karena itu porsi harga diri & emosi tidak dipotong. Tambahan burnout dan anak diambil dari topik yang lemah di kedua ukuran, misalnya cinta dan ucapan seremonial.")

s = slide()
title(s, "Setelah jangkauan disamakan, format dan topik paling menentukan follow",
      "Format reels serta topik anak dan burnout menaikkan follow, sedangkan acara dan boost menurunkannya. Caption jualan cenderung lemah (0,7x), walaupun belum signifikan")
img(s, "c5_forest", 0.6, 1.75, 6.3, 4.9)
example(s, 7.15, 1.8, 2.75, 4.9, True, "Reel · Sep 2026", "Cerita yuk, apa definisi mindfulness menurut kalian?",
        "1.531 jangkauan · 40 follow", "Pertanyaan terbuka di awal caption.", "26")
example(s, 10.0, 1.8, 2.75, 4.9, False, "Carousel · Sep 2026", "Siap untuk mulai perjalanan pemulihanmu? Klik link di bio…",
        "468 jangkauan · 0 follow", "Ajakan beli di feed: orang baru belum siap.", "0")
source(s, "Model regresi binomial negatif pada follow, jangkauan disamakan, garis = interval keyakinan 95%. Caption mengajari (1,6x) dan mengajak cerita (1,5x) arahnya baik, menjual 0,7x, tetapi ketiganya belum signifikan. 260 post, binomial negatif.")
notes(s, "Garis yang tidak menyentuh 1x artinya pengaruhnya nyata. Format reels serta topik anak dan burnout berada di sisi naik, sedangkan acara dan boost di sisi turun. "
         "Tawaran layanan tetap ada, tetapi sebaiknya dipindah ke bio, stories, dan iklan chat.")

# --- Topic portfolio: share of posts vs follow and chat (topic_portfolio.py)
s = slide()
title(s, "Seperempat post 2026 membahas topik yang lemah untuk follow",
      "Empat kelompok teratas mengisi 27% post 2026, tetapi hanya mendatangkan follow 0,6x dan chat 1,1x. Burnout, anak, dan masa kecil baru 12% post, padahal follow-nya 1,2x")
hdr = ["Kelompok konten", "Post 2026", "Follow", "Chat", "Langkah"]
xs, ws = [0.6, 6.1, 7.55, 9.0, 10.75], [5.4, 1.35, 1.35, 1.65, 2.0]
for x, w, h in zip(xs, ws, hdr): text(s, x, 1.78, w, 0.3, h, size=11, color=MUTED, bold=True)
rows = [("Ruang aman & kesepian tanpa perasaan yang disebut", "11%", "0,8x", "1,3x", "UBAH", TERRA),
        ("Cinta & hubungan", "8%", "0,4x", "0,3x ●", "KURANGI", TERRA),
        ("Acara di feed (info, logistik)", "9%", "0,6x", "1,7x", "KE STORIES", TERRA),
        ("Kenalan psikolog di feed: ganti dengan reel psikolog membahas topik", "7%", "0,8x", "1,4x", "UBAH", TERRA),
        ("Karier & jurusan", "25%", "1,1x", "1,3x", "PERTAHANKAN", CREAM_D),
        ("Perasaan disebut jelas: cemas, takut, lelah, cerita", "38%", "1,1x", "1,2x", "PERTAHANKAN", CREAM_D),
        ("Burnout & stres kerja", "6%", "1,5x ●", "0,9x", "PERBESAR", BLUE),
        ("Anak & orang tua", "3%", "1,7x ●", "2,1x", "PERBESAR", BLUE),
        ("Ingatan masa kecil: versi kecilmu, yang kita rindukan", "3%", "1,8x", "0,7x", "UJI", BLUE)]
for i, (g, sh, f, ch, act, col) in enumerate(rows):
    y = 2.12 + i * 0.47
    box(s, 0.6, y, 12.15, 0.42, CREAM_L if i % 2 == 0 else WHITE, line=CREAM)
    text(s, xs[0] + 0.15, y + 0.07, ws[0], 0.3, g, size=12.5, color=INK, bold=True)
    for k, v in ((1, sh), (2, f), (3, ch)):
        text(s, xs[k], y + 0.06, ws[k], 0.3, v, size=13, color=DEEP, bold=k == 1)
    pill(s, xs[4], y + 0.05, act, col, INK if col == CREAM_D else WHITE, w=1.75)
text(s, 0.6, 6.4, 12.15, 0.5, [[("Topik masa kecil masih tahap uji: ", {"bold": True}),
     ("2 dari 7 post membawa hampir semua follow-nya (39 dan 32 follow), dan keduanya mengajak menulis ke diri kecil. Untuk chat, satu-satunya selisih yang kuat di tabel ini adalah cinta & hubungan (0,3x).", {})]],
     size=12, color=INK)
source(s, "Follow: per 1.000 jangkauan organik dibanding rata-rata akun (1,0x), post Jul 2025 sampai Nov 2026. Chat: chat calon klien (DM + rekap leads) 3 hari setelah post, belanja iklan disamakan, post 2026. ● = bukti kuat. Baris bisa beririsan. Kelompok ruang aman disusun dari pengelompokan kata otomatis (lihat lampiran).")
notes(s, "Kelompok kata dari pengelompokan otomatis kita cocokkan dengan hasilnya, dan ternyata porsi post kita belum mengikuti topik yang membawa follow dan chat. "
         "Empat kelompok teratas mengisi sekitar 27% post 2026, tetapi follow-nya hanya 0,6x rata-rata akun. Versi deck sebelumnya juga menyebut chat-nya lemah, tetapi setelah DM ikut dihitung chat kelompok ini 1,1x atau setara hari biasa. "
         "Yang paling besar adalah caption bernada ruang aman dan kesepian yang tidak menyebut perasaan tertentu, misalnya kalimat umum tentang butuh ruang dan merasa sendirian. Kelompok ini muncul dari model kata di lampiran, dan langkahnya kini ‘ubah’: perasaannya disebut dengan jelas supaya lebih kuat untuk follow. "
         "Sebaliknya, burnout, anak, dan ingatan masa kecil baru 12% post 2026, padahal follow-nya 1,2x rata-rata, dan burnout punya hasil per post yang paling konsisten. "
         "Untuk chat, tabel ini tidak memisahkan topik dengan tegas. Selisih yang kuat hanya cinta & hubungan yang lebih rendah (0,3x), sedangkan anak (2,1x) dan acara (1,7x) baru berupa indikasi. Pembeda chat yang lebih jelas ada di slide berikutnya, yaitu tawaran layanan yang di-boost dan topik harga diri & emosi. "
         "Ingatan masa kecil menjanjikan, tetapi baru 7 post dan hasilnya datang dari 2 post yang mengajak pembaca menulis ke versi kecilnya, jadi kita uji dulu dengan 15 sampai 20 post. "
         "Psikolog tetap tampil di feed, tetapi dengan peran yang berbeda. Post perkenalan dan promo yang memuat psikolog hanya mendapat 0,4x sampai 0,8x follow, sedangkan reel saat psikolog membahas suatu topik mencapai 0,9x, dan reel Kak Aviva tentang social anxiety mendapat 36 follow dari 2.385 jangkauan, sekitar 3x rata-rata akun. "
         "Baru 11 reel semacam itu di 2026 dan chat-nya belum berbeda nyata (kelompok kenalan psikolog 1,4x), jadi formatnya kita uji pada slot 2 kalender mingguan.")

# --- ML: topic clustering
s = slide()
title(s, "Mesin menemukan kelompok kata yang menjadi dasar 11 topik konten kita",
      "Kelompok hasil TF-IDF + NMF pada 260 caption. Kelompok ‘ruang aman & kesepian’ (82 post) adalah yang terbesar, dan hasilnya dibahas di slide porsi post vs hasil")
clusters = [("Ruang aman & kesepian", "ruang, butuh, sendirian, aman, merasa, konseling", "82 post"),
            ("Karier & arah", "career compass, karier, arah, potensi, minat", "34 post"),
            ("Ajak komentar", "kolom komentar, tulis, gimana, kantor, absen", "18 post"),
            ("Burnout & quarter-life", "burnout, innerchild, quarterlifecrisis, share, tag", "22 post"),
            ("Program institusi", "rupiah, komunitas, duta, bangga, paham", "22 post"),
            ("Acara", "halloween, hotel, sabtu, career reading, blok m", "36 post")]
for i, (n, kw, cnt) in enumerate(clusters):
    x = 0.6 + (i % 3) * 4.1; y = 1.95 + (i // 3) * 2.15
    box(s, x, y, 3.85, 1.9, CREAM_L)
    text(s, x + 0.3, y + 0.2, 2.6, 0.4, n, size=17, color=DEEP, font=HEAD, bold=True)
    text(s, x + 2.75, y + 0.24, 0.9, 0.35, cnt, size=12, color=MUTED, align=PP_ALIGN.RIGHT)
    text(s, x + 0.3, y + 0.95, 3.3, 0.9, kw, size=14, color=INK, italic=True)
text(s, 0.6, 6.35, 12.1, 0.5, "Kelompok hasil mesin masih tercampur (caption pendek dan dwibahasa), jadi kata teratasnya kita pakai untuk 11 topik yang mencakup 94% post.",
     size=14, color=INK)
source(s, "Model: scikit-learn TF-IDF (kata & frasa 2 kata) + NMF 10 komponen. 6 komponen yang paling jelas ditampilkan.")
notes(s, "Topik konten kita disusun dari kata-kata yang sering muncul bersama di caption kita sendiri, dan kelompok terbesarnya, ruang aman dan kesepian, dibahas di slide porsi post vs hasil.")

# --- Keywords
s = slide()
title(s, "‘Sesi’ melemahkan follow tetapi diikuti chat, ‘burnout’ tidak menonjol",
      "Follow hanya 0,18x untuk ‘sesi’ dan 0,25x untuk ucapan seremonial. Chat 1,8x setelah post ‘sesi’, karena 17 dari 24 post itu post jualan, sedangkan ‘burnout’ hanya 1,1x")
img(s, "c6_keywords", 0.6, 1.75, 12.1, 4.75)
source(s, "Titik penuh = bukti kuat. Hanya kata yang muncul di minimal 8 post (148 kata untuk follow, 159 untuk chat), skala log. Chat di grafik ini belum memperhitungkan iklan; versi dengan iklan disamakan ada di lampiran.")
notes(s, "Tidak ada satu kata pun yang pasti menaikkan follow. Yang jelas terlihat justru kata yang diikuti follow lebih rendah, yaitu ‘sesi’ (0,18x) dan ucapan seremonial (0,25x). "
         "Untuk chat, ‘sesi’ justru naik 1,8x (p 0,04), dan 2,1x saat iklan disamakan. Sebabnya, 17 dari 24 post yang memuat ‘sesi’ adalah post jualan, dan banyak di antaranya di-boost. Jadi ‘sesi’ cocok untuk post atau iklan yang memang bertujuan chat, tetapi tidak untuk post yang bertujuan follow. "
         "Versi deck sebelumnya menyebut ‘burnout’ sebagai sinyal chat terkuat. Setelah DM ikut dihitung, angkanya turun ke 1,1x, dan post ‘komunitas’ (0,75x) juga tidak lagi berbeda nyata dari hari biasa.")

s = slide()
title(s, "Iklan wajah psikolog membawa chat ke WhatsApp, tetapi jarang menjadi klien",
      "Biaya per chat S2 2026 sekitar Rp24 sampai 28 ribu, tetapi hanya 3 dari 46 chat iklan ini yang mengisi formulir. Iklan chat perlu dinilai dari sesi berbayar yang dihasilkannya")
img(s, "c10_campaigns", 0.6, 1.85, 6.0, 2.55)
box(s, 0.6, 4.7, 6.0, 2.0, CREAM_L)
num(s, 0.9, 4.85, 5.4, "7% vs 100%", "Hanya 7% chat dari iklan wajah psikolog yang mengisi formulir, dibanding 100% chat dari post organik", color=MID, size=36)
cards = [("2,0x", "Post bertopik harga diri & emosi diikuti chat 2,0x lebih banyak, walaupun iklan disamakan (bukti kuat)", BLUE),
         ("45", "balasan DM dari stories di 2026. Chat di hari ada story tidak berbeda nyata setelah iklan disamakan (1,1x)", DEEP),
         ("0 dari 10", "Belum ada klien konseling berbayar Okt sampai Nov dari IG (7 dari teman atau relasi). Asesmen berbeda: Career Reading membawa 20 order", TERRA)]
for i, (big, lab, col) in enumerate(cards):
    y = 1.85 + i * 1.65
    box(s, 6.95, y, 5.8, 1.5, WHITE, line=CREAM)
    text(s, 7.25, y + 0.2, 2.0, 0.8, big, size=30, color=col, font=HEAD, bold=True)
    text(s, 9.3, y + 0.22, 3.25, 1.15, lab, size=13, color=INK)
source(s, "65 dari 180 chat di rekap leads punya label kampanye. Biaya per chat memakai DM dan rekap. Sumber: rekap leads 2026, tracker admin konseling (Okt sampai Nov), unduhan data dan pesan Instagram.")
notes(s, "Iklan wajah psikolog mulai Agustus dan membawa orang langsung ke WhatsApp. Biaya per chat S2 sekitar Rp24 sampai 28 ribu bila DM ikut dihitung, tetapi hanya 3 dari 46 chat iklan ini yang mengisi formulir. "
         "Karena itu iklan chat dinilai dari sesi berbayar yang dihasilkannya.")

# --- Chat signals with ad spend held equal (chat_model.py)
s = slide()
title(s, "Setelah iklan disamakan, jualan yang di-boost dan topik emosi membawa chat",
      "Post jualan 2,4x, kata layanan 2,1x, harga diri & emosi 2,0x, dan cemas 2,1x lolos koreksi. Jualan yang di-boost 3,4x, sedangkan jualan organik 1,4x dan tidak nyata")
img(s, "c18_chat_adjusted", 0.6, 1.75, 7.7, 4.85)
box(s, 8.55, 1.8, 4.2, 4.85, CREAM_L)
text(s, 8.85, 2.0, 3.7, 4.5, [[("Cara membaca", {"bold": True, "color": DEEP, "size": 15})],
     "Setiap hari 2026 dihitung sekali. Chat dibandingkan dengan hari biasa setelah belanja iklan tiga hari terakhir, bulan, dan hari dalam seminggu disamakan.",
     "Titik penuh berarti bukti kuat sebelum koreksi. Angka q adalah hasil setelah koreksi karena 39 kelompok diuji sekaligus.",
     [("Kesimpulan", {"bold": True, "color": DEEP})],
     "Chat paling jelas datang dari tawaran layanan yang di-boost dan dari topik emosi. Burnout, salam, pengumuman, dan stories tidak berbeda nyata, sedangkan cinta & hubungan menurunkan chat (0,3x)."],
     size=12, color=INK, space=6)
source(s, "Regresi binomial negatif harian, 1 Jan sampai 21 Nov 2026, galat baku robust. Koreksi Benjamini-Hochberg. Chat = DM calon klien + rekap leads. Iklan menaikkan chat 1,35x per kenaikan satu unit log belanja.")
notes(s, "Chat setelah post bisa saja naik hanya karena iklan sedang tayang, jadi di sini belanja iklan harian ikut disamakan. "
         "Chat di sini sudah memakai DM calon klien ditambah rekap leads, karena rekap leads saja melewatkan sebagian besar chat Januari sampai Juli. "
         "Setelah iklan disamakan, ada enam kelompok yang lolos koreksi uji berganda: post jualan (2,4x), kata layanan (2,1x), kata ‘sesi’ (2,1x), topik harga diri & emosi (2,0x), carousel (3,0x), dan kata cemas (2,1x). "
         "Post jualan dan carousel perlu dibaca hati-hati. Jualan yang di-boost membawa chat 3,4x, sedangkan jualan organik hanya 1,4x dan tidak nyata. Carousel yang di-boost 2,3x, carousel organik 1,2x. Jadi yang membawa chat adalah tawaran yang diiklankan, bukan kalimat jualan di caption. "
         "Topik harga diri & emosi tetap kuat pada post organik saja (2,0x, p 0,002), jadi topik ini bisa menjadi pegangan tim konten untuk chat. "
         "Versi deck sebelumnya menyebut burnout, salam, dan perkenalan psikolog. Dengan data DM, burnout turun ke 0,8x, salam ke 1,0x, dan perkenalan psikolog ke 0,8x, dan ketiganya tidak berbeda nyata. Cinta & hubungan justru menurunkan chat (0,3x).")

# --- Matrix
s = slide()
title(s, "Burnout membawa follow, harga diri & emosi membawa chat",
      "Chat setelah post burnout hanya 1,0x, sedangkan harga diri, karier, dan acara di atas 1,4x. Anak masih kita uji, karena angkanya turun separuh bila satu post terbaiknya dikeluarkan")
img(s, "c7_matrix", 0.6, 1.75, 6.2, 4.85)
quads = [(TERRA, WHITE, "PERBESAR  ·  follow naik jelas, chat tidak turun", "Burnout & stres kerja; anak & orang tua masih diuji"),
         (BLUE, WHITE, "PAKAI UNTUK CHAT  ·  chat naik, follow rata-rata ke bawah", "Harga diri & emosi, acara, iklan jualan dengan wajah psikolog"),
         (CREAM_L, INK, "PAKAI UNTUK FOLLOW  ·  follow naik, chat tidak naik", "Reels karier & jurusan, caption yang mengajari"),
         ("EFE6DD", INK, "KURANGI DI FEED  ·  lemah untuk follow dan chat", "Cinta & hubungan, ucapan seremonial, jualan di caption organik")]
for i, (fill, col, h, body) in enumerate(quads):
    y = 1.85 + i * 1.2
    box(s, 7.1, y, 5.65, 1.08, fill)
    text(s, 7.35, y + 0.14, 5.2, 0.35, h, size=13, color=col, bold=True)
    text(s, 7.35, y + 0.5, 5.2, 0.5, body, size=15, color=col)
source(s, "Tiap lingkaran = satu topik, besar = jumlah post, lingkaran kosong = bergantung pada satu post. Follow: angka per topik setelah jangkauan disamakan. Chat: chat calon klien (DM + rekap leads) 3 hari setelah post dibanding hari biasa, belum memperhitungkan iklan (lihat lampiran).")
notes(s, "Versi deck sebelumnya menempatkan burnout di kotak follow dan chat. Setelah DM ikut dihitung, chat setelah post burnout setara hari biasa, jadi burnout kini dipakai terutama untuk follow. "
         "Kita juga mengecek apakah hasil follow bergantung pada satu post. Burnout tetap kuat: 2,7x turun hanya ke 2,4x bila post terbaiknya dikeluarkan, dan masih signifikan. Anak turun dari 4,2x ke 2,0x dan tidak lagi signifikan (p 0,16), karena post versi kecilmu membawa hampir dua pertiga follow topik ini. Karena itu anak tetap kita perbanyak, tetapi sebagai topik uji. Untuk chat, topik harga diri & emosi yang paling kuat. Saat menyusun kalender, setiap minggu sebaiknya diisi konten dari kotak terakota dan krem, ditambah sedikit dari kotak biru, sedangkan kotak terakhir dipakai sesedikit mungkin. Topik anak baru 9 post, jadi masih perlu data.")

# --- B2C events and partnerships
s = slide()
title(s, "5 dari 9 event B2C lolos ambang follow, tidak satu pun menaikkan chat",
      "Event paling berhasil saat psikolog mengisi materi (Teman Jeda: 54 follow). Event di bawah ambang perlu dinilai dari peserta dan pendapatannya")
img(s, "c11_b2c", 0.6, 1.75, 7.7, 4.85)
camp_cards = [("DI ATAS RATA-RATA", TERRA, WHITE, "Psikolog Teman Journey: 7,7, di atas rata-rata",
               "Terutama saat psikolog mengisi materi: Teman Jeda 54 follow dari 2.184 jangkauan, reel Kak Aviva 36 follow."),
              ("LAYAK DIPERTIMBANGKAN", CREAM_D, INK, "4 event layak diulang: 1,6 sampai 3,3 per 1.000",
               "Meaningful Journey, Mamaya, Telering, TemanVolunteer. Follower TemanVolunteer kebanyakan pencari kerja, jadi biayanya masuk HR."),
              ("DI BAWAH 1,5", BLUE, WHITE, "4 event: jangkauan besar, follow kecil",
               "Career Reading, tes penjurusan, podcast, Halloween. Career Reading tetap layak karena membawa 20 order Career Compass (slide berikutnya).")]
for i, (tag, col, tcol, h, b) in enumerate(camp_cards):
    y = 1.8 + i * 1.65
    box(s, 8.55, y, 4.2, 1.5, CREAM_L)
    pill(s, 8.8, y + 0.15, tag, col, tcol)
    text(s, 8.8, y + 0.5, 3.8, 0.35, h, size=13, color=DEEP, bold=True)
    text(s, 8.8, y + 0.82, 3.8, 0.65, b, size=11, color=INK)
source(s, "9 kampanye Jul 2025 sampai Nov 2026, ditandai dari caption. Chat pada hari kampanye tidak berbeda nyata dari hari biasa (semua p > 0,15). Ambang 1,5 follow per 1.000 adalah keputusan tim.")
notes(s, "Ambang yang kita pakai adalah 1,5 follow per 1.000 jangkauan organik. Kampanye di atas angka itu masih layak dipertimbangkan, "
         "sedangkan yang di bawahnya perlu ditinjau dulu sebelum diulang. "
         "Hanya Psikolog Teman Journey yang melewati rata-rata akun (7,7), terutama ketika psikolognya mengisi materi, "
         "misalnya sesi tanya-jawab Teman Jeda dan reel rating metode dari Kak Aviva. "
         "Meaningful Journey, Mamaya, Telering, dan TemanVolunteer berada di antara 1,6 dan 3,3. "
         "Khusus TemanVolunteer, follower yang datang kebanyakan pencari kerja, jadi biayanya tetap dihitung sebagai biaya HR. "
         "Career Reading, tes penjurusan, podcast Metro TV, dan Halloween berada di bawah 1,5. "
         "Jangkauannya cukup besar karena boost, tetapi follower dan formulirnya sedikit, sehingga event seperti ini lebih tepat dinilai dari peserta dan pendapatannya. Untuk Career Reading, pendapatannya kini terlihat di rekap order Coreitera pada slide berikutnya. "
         "Dua post podcast dan dua post Telering juga tayang di akun partner, sehingga jangkauannya tidak masuk ekspor kita walaupun komentarnya paling banyak (31 dan 32).")

# --- Career Compass orders brought in by TJ (coreitera_orders.py; Telering and BI excluded)
s = slide()
title(s, "Career Reading lemah untuk follow, tetapi membawa 20 dari 36 order asesmen",
      "Sampel order Januari sampai Juni 2026 tanpa Telering dan BI: 20 dari event karier, 9 dari iklan, dan 7 dari organik. Event karier sebaiknya dinilai dari jumlah order yang dibawanya")
bar(s, 0.6, 1.8, 7.4, 3.9, ["Career Reading di Mamaya (Jan)", "Iklan Career Compass (Jan–Mar)", "Organik TJ (Feb–Jun)", "Career Reading 1-on-1 (Feb–Apr)"],
    [14, 9, 7, 6], [TERRA, CREAM_D, BLUE, TERRA], fmt='0', title_txt="Sampel order Career Compass yang dibayar, per sumber", maxv=17)
box(s, 0.6, 5.85, 7.4, 0.95, CREAM_L)
text(s, 0.85, 5.95, 7.0, 0.8, [[("Rp6,68 juta dibayar. ", {"bold": True, "color": DEEP}),
     ("Rp3,34 juta masuk ke Coreitera, Rp1,43 juta ke TJ, dan Rp1,86 juta ke psikolog. Event karier menyumbang Rp4,53 juta (68%).", {})]],
     size=13, color=INK, anchor=MSO_ANCHOR.MIDDLE)
order_cards = [("EVENT", TERRA, WHITE, "Satu akhir pekan di Mamaya: 14 order, 57 follow",
                "Artinya, ada kira-kira 1 order untuk setiap 4 follow. 12 dari 14 order memilih paket Complete yang sudah termasuk sesi psikolog."),
               ("ORGANIK", BLUE, WHITE, "Tanpa event, order turun ke 2 per bulan",
                "Mei dan Juni hanya berisi order organik. 4 dari 7 order organik memilih paket Complete."),
               ("UKUR", CREAM_D, INK, "Order Career Reading Juli belum tercatat",
                "Sampel berhenti 17 Juni. Beri kode voucher Career Compass per event supaya order bisa dihitung per post.")]
for i, (tag, col, tcol, h, b) in enumerate(order_cards):
    y = 1.8 + i * 1.7
    box(s, 8.35, y, 4.4, 1.55, CREAM_L)
    pill(s, 8.6, y + 0.15, tag, col, tcol, w=0.95)
    text(s, 8.6, y + 0.5, 4.0, 0.35, h, size=13, color=DEEP, bold=True)
    text(s, 8.6, y + 0.85, 4.0, 0.65, b, size=11, color=INK)
source(s, "Sampel rekap order Coreitera (tidak setahun penuh), 22 Jan sampai 17 Jun 2026, hanya yang sudah dibayar. Tanpa Telering, BI, dan order uji internal. Order event Feb sampai Apr dianggap Career Reading 1-on-1 (perlu dikonfirmasi).")
notes(s, "Selain follow dan chat, ada ukuran ketiga yang perlu dihitung, yaitu order asesmen Career Compass yang datang lewat Teman Journey. "
         "Datanya sampel dari rekap order, tidak mencakup setahun penuh, jadi yang dibaca adalah perbandingan antarsumber dan tidak dipakai sebagai total tahunan. "
         "Order Telering dan BI tidak dihitung karena keduanya kerja sama B2B dan tidak berasal dari Instagram atau event. "
         "Event Career Reading di Mamaya pada akhir Januari membawa 14 order dari 35,8 ribu jangkauan dan 57 follow, padahal follow per 1.000 jangkauannya hanya sekitar 1,6. "
         "Career Reading 1-on-1 pada Februari sampai April menambah 6 order, sementara chat pada hari kampanye event tidak berbeda dari hari biasa. "
         "Event karier sebaiknya dinilai dari order dan pendapatannya, karena follow dan chat tidak menangkap hasilnya. "
         "Iklan yang mengarah ke Career Compass pada Januari membawa 9 order. Biaya per order-nya belum bisa dihitung karena belanja iklan Januari juga dipakai untuk iklan chat psikolog. "
         "Pembagian order Februari sampai April ke Career Reading masih asumsi dan perlu dikonfirmasi admin.")

# --- Coreitera -> TJ: the return flow
s = slide()
title(s, "Hampir 500 pengguna Coreitera datang dari TJ, arus baliknya belum tercatat",
      "Formulir chat TJ belum punya pilihan Coreitera, jadi chat dari sana tercampur di ‘website/Google/event’. Ada empat langkah agar pengguna asesmen kembali menjadi follower dan chat TJ")
box(s, 0.6, 1.85, 4.3, 2.3, TERRA)
text(s, 0.9, 2.0, 3.8, 0.3, "TJ → COREITERA", size=12, color=CREAM, bold=True)
text(s, 0.9, 2.3, 3.8, 0.8, "±500", size=44, color=WHITE, font=HEAD, bold=True)
text(s, 0.9, 3.15, 3.8, 0.9, "pengguna Coreitera datang dari TJ. Dalam sampel Januari sampai Juni, 36 di antaranya membayar.", size=13, color=CREAM_L)
box(s, 0.6, 4.35, 4.3, 2.35, BLUE)
text(s, 0.9, 4.5, 3.8, 0.3, "COREITERA → TJ", size=12, color=CREAM_L, bold=True)
text(s, 0.9, 4.8, 3.8, 0.8, "25 dari 36", size=44, color=WHITE, font=HEAD, bold=True)
text(s, 0.9, 5.65, 3.8, 1.0, "order sampel memilih paket Complete yang memuat sesi psikolog TJ. Follow dan chat dari Coreitera belum tercatat.", size=13, color=WHITE)
steps = [("UNTUK FOLLOW", TERRA, WHITE, "Halaman hasil mengajak follow @temanjourney_id",
          "Tautkan seri reels karier di halaman hasil dan email ke ±500 pengguna, karena topik bingung jurusan membawa follow."),
         ("UNTUK CHAT", BLUE, WHITE, "Hasil asesmen ditutup dengan ajakan cerita ke psikolog",
          "Tombol WhatsApp TJ berkode CC, dan pengguna paket Coffee ditawari naik ke Complete atau undangan Career Reading berikutnya."),
         ("UNTUK KONTEN", CREAM_D, INK, "Pola hasil Career Compass jadi bahan post TJ",
          "Angka gabungan tanpa nama, misalnya minat yang paling sering muncul, menjadi carousel atau reel karier dengan data sendiri."),
         ("UNTUK MENGUKUR", DEEP, WHITE, "Tambah sumber ‘Coreitera’ di formulir chat",
          "Setiap tautan dari Coreitera ke TJ memakai kode kampanye, sehingga follow, chat, dan sesi dari Coreitera terhitung per bulan.")]
for i, (tag, col, tcol, h, b) in enumerate(steps):
    x = 5.2 + (i % 2) * 3.8; y = 1.85 + (i // 2) * 2.45
    box(s, x, y, 3.6, 2.3, CREAM_L)
    pill(s, x + 0.25, y + 0.2, tag, col, tcol)
    text(s, x + 0.25, y + 0.62, 3.1, 0.7, h, size=14, color=DEEP, bold=True)
    text(s, x + 0.25, y + 1.3, 3.1, 0.95, b, size=11, color=INK)
source(s, "±500 pengguna: data internal Coreitera. 25 dari 36: sampel rekap order Jan sampai Jun 2026. Sumber chat: rekap leads 2026, 12 chat berlabel ‘website/Google/event’.")
notes(s, "Hubungan TJ dan Coreitera saat ini baru berjalan satu arah. TJ membawa hampir 500 pengguna ke Coreitera, sedangkan dampak Coreitera ke TJ hanya terlihat dari paket Complete yang memuat sesi psikolog TJ. "
         "Follow dan chat yang datang dari Coreitera belum bisa dihitung karena formulir chat TJ tidak punya pilihan sumber Coreitera. "
         "Langkah yang paling cepat adalah menambah pilihan itu dan memberi kode kampanye pada setiap tautan dari Coreitera, supaya tiga langkah lainnya bisa dinilai setelah tiga bulan. "
         "Untuk konten, yang dipakai hanya angka gabungan tanpa nama, dan sebaiknya disetujui dulu oleh tim Coreitera.")

# --- Contributors
s = slide()
title(s, "Terima kasih: 20 kontributor ikut membawa follow dan chat kita",
      "Urutannya berdasarkan follow ditambah chat dari iklan yang memakai nama mereka. Angka ini dipakai untuk berterima kasih, tidak untuk menilai siapa pun")
img(s, "c12_people", 0.6, 1.7, 12.1, 5.0)
source(s, "Nama di caption, Jul 2025 sampai Nov 2026. Post dengan beberapa nama dihitung untuk semuanya. Belum masuk: Teman Jeda (54 follow, tanpa nama) dan post di akun partner. Akun sumber repost tidak dihitung.")
notes(s, "Daftar kontributor ini dibuat untuk berterima kasih kepada semua orang yang tampil di konten kita, sehingga angkanya tidak dipakai untuk menilai siapa pun. "
         "Urutannya berdasarkan follow ditambah chat dari iklan yang memakai nama mereka. "
         "Kak Laras berada paling atas karena reel Broken Strings yang di-boost mendatangkan 102 follow. "
         "Kak Vania dan Kak Nabila lebih banyak menyumbang chat lewat iklan, masing-masing 23 dan 11 chat. "
         "Beberapa kontribusi belum tercatat, misalnya sesi Teman Jeda yang mendatangkan 54 follow walaupun captionnya tidak menyebut nama psikolog. "
         "Post kolaborasi di akun partner juga belum masuk karena jangkauannya tidak ada di ekspor kita.")

# --- Opening lines
s = slide()
title(s, "Kalimat pertama menentukan: pengumuman dan salam paling lemah",
      "Pembaca hanya melihat sekitar 125 karakter pertama sebelum ‘selengkapnya’. Caption yang dibuka dengan pengumuman hanya mendapat 2,0 follow per 1.000 (rata-rata 4,6), dan pembuka salam juga lemah untuk follow")
img(s, "c13_openings", 0.6, 1.75, 7.7, 4.85)
cards = [("2,0", "follow per 1.000 jangkauan untuk pembuka pengumuman atau event, kurang dari separuh rata-rata (28 post)", TERRA, WHITE),
         ("1,6x", "chat setelah pembuka pengumuman pada biaya iklan yang setara. Ini masih sinyal awal yang perlu diuji lagi", BLUE, WHITE),
         ("5,0", "follow untuk kalimat biasa dengan kata perasaan bila satu reel (51 follow) dikeluarkan. Angka 8,6 belum bisa jadi pegangan", CREAM_D, INK)]
for i, (big, lab, fill, col) in enumerate(cards):
    y = 1.8 + i * 1.65
    box(s, 8.55, y, 4.2, 1.5, fill)
    text(s, 8.8, y + 0.18, 1.6, 0.8, big, size=28, color=col, font=HEAD, bold=True)
    text(s, 10.35, y + 0.2, 2.25, 1.2, lab, size=12, color=col)
source(s, "Kalimat pertama adalah sekitar 125 karakter sebelum ‘selengkapnya’. Titik penuh berarti bukti cukup kuat, angka dalam kurung adalah jumlah post organik, dan garis hitam tegak adalah angka tanpa satu post terbaik. Formulir IG hanya 17 sepanjang 2026.")
notes(s, "Kalimat pertama caption kita kelompokkan menjadi enam jenis, karena hanya bagian itu yang terbaca sebelum orang menekan ‘selengkapnya’. "
         "Hasil yang paling bisa dipegang ada di bagian bawah grafik itu. Pembuka pengumuman dan event hanya mendatangkan 2,0 follow per 1.000 jangkauan dari 28 post, atau kurang dari separuh rata-rata akun. "
         "Chat setelahnya naik 1,3x tanpa penyesuaian dan 1,6x saat iklan disamakan, tetapi belum lolos koreksi uji berganda (q 0,13). "
         "Salam dan ucapan hari besar juga lemah untuk follow, sedangkan chat setelahnya setara hari biasa. "
         "Angka 8,6 di baris paling atas sebagian besar berasal dari satu reel tentang kerja beda jurusan, yang mendatangkan 51 follow. "
         "Tanpa reel itu, kelompoknya turun ke 5,0 atau setara rata-rata akun. "
         "Di kedua kelompok yang memakai kata perasaan, separuh post mendapat kurang dari 1 follow per 1.000 jangkauan. "
         "Hasil follow lebih ditentukan oleh format reels dan topik karier atau burnout daripada oleh jenis kalimat pembuka.")

# --- Opening lines: plain playbook for the content team (use / test / avoid)
s = slide()
title(s, "Buka caption dengan isi, letakkan pengumuman dan salam di kalimat kedua",
      "Dua reel karier dengan jangkauan mirip memberi contoh paling jelas: yang dibuka dengan pertanyaan mendapat 52 follow, yang dibuka ‘this weekend’ hanya 5")
cols = [(TERRA, WHITE, "PAKAI SEKARANG", "Langsung ke isi: hasil stabil",
         "5,5", "follow per 1.000 untuk kalimat tanya dan 4,9 untuk kalimat biasa (146 post, hasilnya konsisten)",
         ["Tanyakan atau sebut situasi yang sedang dialami pembaca",
          "Info acara, harga, dan link baru muncul di kalimat berikutnya"],
         "“Pernah nggak sih merasa: ‘Kenapa kerjaan ini rasanya nggak cocok ya buat aku?’”",
         "Reel karier: 52 follow dari 4.188 jangkauan"),
        (BLUE, WHITE, "UJI DULU", "Sebut perasaan: belum pasti",
         "8,6", "follow per 1.000, tetapi turun ke 5,0 bila satu reel dikeluarkan. Hasil ini menjanjikan, tetapi belum pasti",
         ["Pakai kata perasaan di kalimat pertama: capek, takut, bingung, cemas",
          "Uji di 15 sampai 20 post pada Q1 2027"],
         "“Masih takut buat career switch karena ngerasa harus mulai dari nol lagi?”",
         "Reel karier: 28 follow dari 1.885 jangkauan"),
        (CREAM_L, INK, "HINDARI", "Pengumuman di depan: lemah",
         "2,0", "follow per 1.000 untuk pembuka pengumuman, kurang dari separuh rata-rata (28 post)",
         ["Judul acara, tanggal, ‘this weekend’, ‘webinar’ di kalimat pertama",
          "‘Halo, mari berkenalan…’ dan ‘Selamat Hari…’ sebagai kalimat pertama"],
         "“‼️this Weekend: Career Reading Minggu, 26 Juli 2026‼️”",
         "Reel karier: 5 follow dari 3.821 jangkauan, padahal topiknya sama dengan contoh kiri")]
for i, (fill, col, tag, head, big, cap, items, ex, res) in enumerate(cols):
    x = 0.6 + i * 4.13
    box(s, x, 1.75, 3.95, 5.0, fill)
    pill(s, x + 0.25, 1.97, tag, DEEP if fill == CREAM_L else WHITE, color=WHITE if fill == CREAM_L else fill)
    text(s, x + 0.25, 2.42, 3.45, 0.4, head, size=16, color=col, font=HEAD, bold=True)
    text(s, x + 0.25, 2.9, 1.25, 0.6, big, size=28, color=col, font=HEAD, bold=True)
    text(s, x + 1.45, 2.95, 2.3, 0.8, cap, size=10.5, color=col)
    text(s, x + 0.25, 3.85, 3.45, 1.2, [[("•  " + t, {})] for t in items], size=12, color=col, space=6)
    text(s, x + 0.25, 5.15, 3.45, 0.25, "CONTOH DARI AKUN KITA", size=9, color=col, bold=True)
    text(s, x + 0.25, 5.4, 3.45, 0.75, [[(ex, {"italic": True})]], size=12, color=col, font=HEAD)
    text(s, x + 0.25, 6.2, 3.45, 0.45, res, size=10.5, color=col)
source(s, "Contoh diambil dari post kita sendiri sebagai ilustrasi dan belum membuktikan sebab-akibat. Angka follow dihitung dari post organik Juli 2025 sampai November 2026.")
notes(s, "Temuan tentang kalimat pembuka kita ubah menjadi tiga keputusan untuk tim konten. "
         "Yang bisa langsung dipakai adalah kalimat pertama yang langsung masuk ke isi, baik berupa pertanyaan maupun pernyataan tentang situasi pembaca. "
         "Kelompok ini berisi 146 post, jumlah yang cukup besar untuk dipegang, dan hasilnya berada di sekitar rata-rata akun sehingga aman dijadikan pola dasar. "
         "Menyebut perasaan secara langsung masih perlu diuji, karena angka 8,6 sebagian besar datang dari satu reel. "
         "Yang perlu dihindari adalah pengumuman dan salam di kalimat pertama. "
         "Dua reel karier dengan jangkauan yang mirip menunjukkan selisihnya dengan jelas: pembuka ‘this weekend’ mendapat 5 follow, sedangkan pembuka ‘Pernah nggak sih merasa’ mendapat 52. "
         "Info acaranya tetap boleh ditulis, asalkan diletakkan setelah kalimat pertama.")

# --- Content recipes (frequent itemsets)
s = slide()
title(s, "Bingung jurusan membawa follow, caption panjang soal karier membawa chat",
      "Kata ‘bingung arah’ muncul di 11 dari 22 post dengan follow tertinggi. Caption panjang soal karier diikuti chat di atas normal pada 21 dari 41 post, atau separuhnya, padahal rata-rata semua post 31%")
img(s, "c14_recipes", 0.6, 1.75, 12.1, 4.9)
source(s, "Kombinasi format, topik, kata, pembuka, tugas caption, dan hari tayang dicari otomatis dari 260 post. Resep hanya dipakai bila berlaku sebelum dan sesudah Juli 2026 dengan minimal 10 post. Titik penuh = bukti kuat.")
notes(s, "Unsur yang sering muncul bersama di post terbaik kita cari secara otomatis, jadi yang dinilai adalah gabungannya, misalnya format tertentu yang dipakai untuk topik dan kata tertentu. "
         "Untuk follow, kata yang menyebut kebingungan arah atau beda jurusan muncul di 11 dari 22 post, padahal rata-ratanya hanya 1 dari 4 post. "
         "Untuk chat, resep terkuat adalah caption panjang tentang karier, yaitu 21 dari 41 post diikuti chat di atas normal, padahal rata-rata akun 31%. Kata layanan yang digabung dengan pengumuman (9 dari 13) atau dengan kata burnout dan kerja (12 dari 21) juga di atas rata-rata. "
         "Resep chat di versi deck sebelumnya, yaitu lelah yang dibahas sebagai perasaan, hanya 4 dari 17 setelah DM ikut dihitung. "
         "Bagian bawah grafik berisi kombinasi yang jarang diikuti hasil di atas normal, misalnya perkenalan psikolog di feed dan topik cinta di hari kerja. "
         "Kita hanya memakai resep yang arahnya sama pada data sebelum dan sesudah Juli 2026, supaya hasilnya tidak bergantung pada satu post yang viral.")

# --- Engagement: which engagement goes with follows (engagement.py)
s = slide()
title(s, "Save sejalan dengan follow, share justru turun saat follow naik",
      "Dari S2 2025 ke S2 2026, save per 1.000 jangkauan naik dari 3,1 ke 7,0 bersama follow (1,9 ke 6,4). Karena itu, save kita jadikan ukuran engagement utama untuk pertumbuhan")
img(s, "c15_engagement", 0.6, 1.75, 6.1, 4.85)
example(s, 7.0, 1.8, 2.8, 4.9, True, "Carousel · Jul 2026", "Kadang, yang kita rindukan dari masa kecil bukan cuma bermain…",
        "30 save · 39 follow", "Dari 2.184 jangkauan: banyak disimpan, banyak yang follow.", "17,9")
example(s, 9.95, 1.8, 2.8, 4.9, False, "Gambar kutipan · Des 2025", "Sometimes effort feels invisible…",
        "46 share · 0 follow", "Dari 955 jangkauan: banyak dibagikan, tidak ada yang follow.", "0")
source(s, "Post organik dengan jangkauan minimal 200 (174 post). Like dan komentar tidak berhubungan dengan follow. Share S2 2025 tinggi karena banyak kutipan dan ucapan.")
notes(s, "Dari empat jenis engagement, hanya save yang bergerak searah dengan follow. Post yang banyak disimpan cenderung juga banyak mendatangkan follow (korelasi 0,34), "
         "sedangkan share sedikit berlawanan arah (minus 0,14) dan like tidak berhubungan sama sekali. "
         "Dugaan kita, share membawa post ke teman-teman si pembagi yang sudah mengenal kita, atau orang hanya meneruskan kutipan, sementara orang yang menyimpan post ingin membaca lagi dan karena itu mau mengikuti akun. Dugaan ini belum bisa dibuktikan dengan data ekspor. "
         "Pada S2 2025 share per 1.000 jangkauan mencapai 12,7 dari kutipan dan ucapan, tetapi follow hanya 1,9, sedangkan pada S2 2026 polanya berbalik. "
         "Karena itu tim konten memantau save per 1.000 jangkauan 48 jam setelah tayang, dengan rata-rata akun 5,4.")

s = slide()
title(s, "Hanya 3 dari 116 post menang di share, save, dan follow sekaligus",
      "Tidak ada topik atau format yang stabil di keempat ukuran. Burnout paling mendekati, tetapi tanpa satu post terbaiknya follow turun ke 4,4, sedikit di bawah rata-rata 4,6")
img(s, "c16_trifecta", 0.6, 1.75, 7.7, 4.85)
tri_cards = [("REELS", TERRA, WHITE, "Reels: follow naik, share turun",
              "Share reels 0,6x carousel (bukti kuat), tetapi follow-nya 6,3 per 1.000, sehingga reels tetap format utama untuk follow."),
             ("CINTA & HUBUNGAN", CREAM_D, INK, "Komentar 5x lipat, follow dan chat lemah",
              "Topik ini ramai di komentar (bukti kuat), tetapi follow 0,4x dan chat 0,3x, jadi cukup dipakai sesekali untuk interaksi."),
             ("KENALAN PSIKOLOG", BLUE, WHITE, "Save paling rendah di antara topik feed",
              "Save 0,4x (bukti kuat), chat 1,2x dan tidak berbeda nyata. Wajah psikolog lebih kuat sebagai iklan chat daripada sebagai post feed.")]
for i, (tag, col, tcol, h, b) in enumerate(tri_cards):
    y = 1.8 + i * 1.65
    box(s, 8.55, y, 4.2, 1.5, CREAM_L)
    pill(s, 8.8, y + 0.15, tag, col, tcol)
    text(s, 8.8, y + 0.5, 3.8, 0.35, h, size=13, color=DEEP, bold=True)
    text(s, 8.8, y + 0.82, 3.8, 0.65, b, size=11, color=INK)
source(s, "Indeks = angka kelompok dibagi rata-rata akun (1,0x); share, save, follow per 1.000 jangkauan organik; chat = chat calon klien (DM + rekap leads) 3 hari setelah post, belum memperhitungkan iklan. 3 dari 116: post organik dengan jangkauan ≥ 500. Save gambar tunggal naik karena satu post rekrutmen.")
notes(s, "Setiap kelompok dinilai dengan empat ukuran sekaligus, yaitu share, save, follow, dan chat. Warna terakota berarti di atas rata-rata akun dan biru berarti di bawahnya. "
         "Dari 116 post organik dengan jangkauan minimal 500, hanya 3 yang mengalahkan rata-rata akun di share, save, dan follow sekaligus: reel karier Februari, gambar rekrutmen Juli, dan carousel persiapan menikah Oktober. "
         "Burnout menjadi satu-satunya topik yang di atas rata-rata di keempat kolom, tetapi angkanya bergantung pada satu carousel Juli, jadi perlu diuji lagi. "
         "Pembuka pengumuman menurunkan like (0,56x), save (0,51x), dan komentar (0,31x), semuanya p < 0,05, sedangkan chat setelahnya tidak berbeda nyata (1,3x). "
         "Untuk chat, satu-satunya selisih yang nyata di sini adalah cinta & hubungan, yang lebih rendah (0,3x).")

s = slide()
title(s, "Model ML tidak bisa menebak like, save, dan follow dari topik atau format",
      "Hanya share yang sebagian tertebak (24%), dan penentunya waktu serta format. Hasil lainnya ditentukan eksekusi tiap post, jadi uji cepat lebih berguna daripada rumus")
img(s, "c17_ml_engagement", 0.6, 1.75, 6.1, 4.85)
box(s, 7.0, 1.8, 5.75, 4.9, CREAM_L)
text(s, 7.3, 2.0, 5.2, 0.4, "Yang dipakai tim konten", size=18, color=DEEP, font=HEAD, bold=True)
ml_acts = [("1", "Cek save per 1.000 jangkauan 48 jam setelah tayang. Rata-rata akun 5,4."),
           ("2", "Post organik yang save dan follow-nya di atas rata-rata diulang sebagai reel atau di-boost."),
           ("3", "Ajakan menulis di kolom komentar tidak menaikkan save atau komentar (26 post), jadi ajakan cukup satu kalimat di akhir.")]
for i, (n, a) in enumerate(ml_acts):
    y = 2.6 + i * 1.3
    c = box(s, 7.3, y, 0.55, 0.55, TERRA, shape=MSO_SHAPE.OVAL)
    text(s, 7.3, y, 0.55, 0.55, n, size=18, color=WHITE, font=HEAD, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    text(s, 8.05, y - 0.02, 4.5, 1.2, a, size=14, color=INK)
source(s, "Gradient boosting (Poisson, bobot jangkauan), uji silang 5 lipat diulang 6 kali, 216 post organik. Fitur: format, topik, tugas caption, pembuka, semester. 0% = sama dengan menebak rata-rata akun.")
notes(s, "Model mesin dilatih untuk menebak like, save, share, komentar, dan follow per 1.000 jangkauan dari format, topik, tugas caption, pembuka, dan semester, lalu diuji pada post yang tidak ikut dilatih. "
         "Angka di kiri menunjukkan seberapa jauh tebakan model lebih baik daripada menebak rata-rata akun untuk setiap post. "
         "Untuk share, model menebak 24% lebih baik, terutama karena share turun tajam sejak 2026 dan karena reels jarang dibagikan. "
         "Untuk save, like, komentar, dan follow, tebakan model justru lebih buruk daripada rata-rata. Artinya perbedaan antarpost lebih banyak ditentukan oleh eksekusi, seperti kalimat pertama, visual, dan waktu tayang, daripada oleh kategori kontennya. "
         "Karena itu aturan yang dipakai adalah uji cepat: lihat save dan follow 48 jam pertama, lalu ulangi atau perbesar post yang lolos. "
         "Regresi binomial negatif per ukuran (engagement.py) memberi hasil yang sejalan dengan slide sebelumnya.")

# --- Content team guide
s = slide()
title(s, "Follow dan chat butuh resep berbeda, dan jualan sebaiknya keluar dari feed",
      "Untuk follow, buat reels pendek tentang karier dan burnout. Untuk chat, tulis caption panjang soal emosi atau karier yang mengajak bercerita, dan tawarkan sesi lewat iklan")
cols = [("UNTUK FOLLOW: reels karier & burnout", TERRA, WHITE,
         ["Angkat kebingungan arah: beda jurusan, kuliah linear, salah jurusan",
          "Capek dan burnout dalam konteks kerja, dengan bahasa santai",
          "Reels dengan caption pendek",
          "Kalimat pertama langsung masuk ke isi tanpa pengumuman atau salam"],
         "“kerja beda jurusan bukan berarti gagal.”", "Reels, 51 follow dari 1.941 jangkauan"),
        ("UNTUK CHAT: emosi dan karier", BLUE, WHITE,
         ["Bahas harga diri, cemas, atau karier dari sisi perasaan pembaca",
          "Caption panjang yang ditutup ajakan bercerita",
          "Tawarkan sesi lewat iklan click-to-message, sehingga caption organik bebas dari jualan",
          "Tetap jalankan iklan kecil dengan wajah psikolog"],
         "“berapa kali kita menyembunyikan rasa lelah di balik kata ‘aku baik-baik saja’?”", "Carousel, chat 3 hari setelahnya di atas normal"),
        ("KURANGI DI FEED: jualan dan seremonial", CREAM_L, INK,
         ["Kalimat jualan dan logistik event di caption, pindahkan ke stories dan iklan",
          "Ucapan seremonial: terima kasih, selamat",
          "Perkenalan psikolog tanpa topik: ganti dengan reel psikolog yang membahas burnout atau bingung arah",
          "Carousel karier yang hanya berisi informasi"],
         "Kata seremonial: 3 dari 37 post masuk 25% teratas untuk follow", "")]
for i, (h, fill, col, items, ex, exs) in enumerate(cols):
    x = 0.6 + i * 4.13
    box(s, x, 1.8, 3.95, 4.95, fill)
    text(s, x + 0.25, 2.0, 3.45, 0.4, h, size=14, color=col, bold=True)
    text(s, x + 0.25, 2.5, 3.45, 2.6, [[("•  " + t, {})] for t in items], size=13, color=col, space=8)
    text(s, x + 0.25, 5.15, 3.45, 0.9, [[(ex, {"italic": True})]], size=13, color=col, font=HEAD)
    if exs: text(s, x + 0.25, 6.25, 3.45, 0.35, exs, size=11, color=col)
source(s, "Resep adalah pola, belum bukti sebab-akibat. Uji di kalender Q1 2027: 15 sampai 20 post per resep, lalu bandingkan dengan post lain.")
notes(s, "Follow dan chat memerlukan resep yang berbeda, dan slide ini bisa langsung dipakai saat menyusun kalender. Follower banyak datang dari kebingungan arah karier dan kuliah yang dikemas pendek dalam reels, "
         "sedangkan chat datang dari topik harga diri dan emosi, atau karier, dalam caption panjang yang mengajak bercerita. "
         "Kalimat jualan sebaiknya dipindah ke stories dan iklan. Di caption organik, jualan melemahkan follow dan tidak menambah chat (1,4x, tidak nyata), sedangkan tawaran yang di-boost membawa chat 3,4x. "
         "Saran tayang di akhir pekan dari versi deck sebelumnya kita hapus, karena tidak bertahan setelah DM ikut dihitung. "
         "Semua ini masih berupa pola, sehingga setiap resep perlu diuji dengan 15 sampai 20 post di Q1 2027 sebelum kita jadikan aturan tetap.")

# --- Untapped adjacent topics (benchmark: 12 latest posts of @ibunda.id and @riliv, accessed 25 Nov 2026)
s = slide()
title(s, "Karier belum digarap Ibunda dan Riliv; ada lima topik dekat untuk kita uji",
      "Dari 24 post terbaru kedua akun, ada dua topik untuk follow (imposter syndrome, cari kerja) dan tiga untuk chat (lelah di badan, sesi pertama, pencapaian akhir tahun)")
hdr = ["Topik untuk diuji", "Dekat dengan resep kita", "Sinyal dari luar", "Post TJ", "Uji untuk"]
xs, ws = [0.6, 3.75, 6.6, 9.95, 11.35], [3.0, 2.7, 3.2, 1.25, 1.4]
for x, w, h in zip(xs, ws, hdr): text(s, x, 1.85, w, 0.3, h, size=11, color=MUTED, bold=True)
rows = [("Imposter syndrome di kerja pertama", "Bingung arah / beda jurusan", "Tidak muncul di 24 post terbaru keduanya, jadi ruangnya masih terbuka", "0", "Follow", TERRA),
        ("Cari kerja dan PHK: “lamaran nggak dibalas”", "Bingung arah / beda jurusan, dibingkai sebagai perasaan", "Tidak muncul di 24 post terbaru keduanya", "0", "Follow", TERRA),
        ("Lelah yang terasa di badan: lambung, susah tidur", "Topik harga diri & emosi", "Riliv: stres dan asam lambung. Ibunda: menangis sampai menjelang pagi", "5", "Chat", BLUE),
        ("Sesi pertama nggak nyaman? Itu wajar", "Topik perasaan + ajak cerita", "Dibahas Ibunda 24 Nov, menjawab rasa takut sebelum booking", "0", "Chat & formulir", BLUE),
        ("Pencapaian sederhana tahun ini (Desember)", "Topik perasaan + ajak cerita", "Ibunda: 13 rb like, 52 komentar, tertinggi di 12 post terbarunya", "6", "Chat", BLUE)]
for i, (t1, t2, t3, n, goal, col) in enumerate(rows):
    y = 2.25 + i * 0.86
    box(s, 0.6, y, 12.15, 0.76, CREAM_L if i % 2 == 0 else WHITE, line=CREAM)
    text(s, xs[0] + 0.15, y + 0.12, ws[0] - 0.2, 0.6, t1, size=13, color=INK, bold=True)
    text(s, xs[1], y + 0.12, ws[1] - 0.15, 0.6, t2, size=12, color=INK)
    text(s, xs[2], y + 0.12, ws[2] - 0.15, 0.6, t3, size=11, color=MUTED)
    text(s, xs[3], y + 0.12, ws[3], 0.5, n, size=18, color=INK, font=HEAD, bold=True)
    pill(s, xs[4], y + 0.2, goal, col, w=1.3)
text(s, 0.6, 6.6, 12.1, 0.35, [[("Kita serahkan ke mereka: ", {"bold": True}), ("cinta dan pasangan. Topik ini muncul di 7 dari 24 post terbaru Ibunda dan Riliv, sementara di akun kita hanya 1,9 follow per 1.000 (rata-rata 4,6).", {})]], size=12, color=INK)
source(s, "Sumber: 12 post terbaru @ibunda.id (715 rb follower) dan @riliv (383 rb), diakses 25 Nov 2026. Like bukan follow, jadi ini sinyal minat yang perlu diuji.")
notes(s, "Kita membaca 12 post terbaru Ibunda.id dan Riliv, lalu mencocokkannya dengan caption kita sendiri untuk mencari topik yang dekat dengan resep kita tetapi jarang kita pakai. "
         "Untuk follow, kandidatnya adalah imposter syndrome di kerja pertama dan cari kerja, karena keduanya bersebelahan dengan topik bingung arah yang hasilnya sudah konsisten. "
         "Kedua pesaing juga tidak membahas karier di post terbaru mereka, sehingga ruang ini masih terbuka untuk kita. "
         "Namun post kita tentang fresh graduate yang isinya informasi hanya mendapat 0,5 follow per 1.000, jadi topik ini perlu dikemas sebagai perasaan. "
         "Untuk chat, kandidat terkuat adalah lelah yang terasa di badan dan rasa tidak nyaman setelah sesi pertama. Refleksi pencapaian akhir tahun bisa langsung dicoba bulan Desember, karena post serupa di Ibunda mendapat 52 komentar. "
         "Cinta dan pasangan sebaiknya kita biarkan, karena pesaing sering membahasnya dan di akun kita hasilnya lemah. "
         "Angka pesaing berupa jumlah like yang belum tentu berubah menjadi follow, sehingga setiap topik tetap perlu diuji dengan 15 sampai 20 post.")

# --- Parent/child and counseling topics (our 2026 posts, chat_model.py, dm_funnel.py, competitor sample 25 Nov 2026)
s = slide()
title(s, "Topik anak dari sisi anak dewasa, topik konseling dari harga diri & emosi",
      "Separuh follower kita berusia 25 sampai 34 tahun, jadi mereka membaca topik keluarga dari sisi anak. Topik emosi membawa chat, "
      "lalu iklan wajah psikolog mengubahnya menjadi pertanyaan sesi")
for x, tag, col in [(0.6, "ANAK & ORANG TUA", TERRA), (6.75, "KONSELING", BLUE)]:
    box(s, x, 1.8, 6.0, 4.45, CREAM_L)
    pill(s, x + 0.25, 1.98, tag, col)
    text(s, x + 0.25 + 0.16 + 0.095 * len(tag) + 0.15, 2.0, 3.5, 0.3, "Perbanyak", size=12, color=MUTED, bold=True)
grow = [("Masa kecil dan versi kecilmu, dijadikan seri",
         "33,8 dan 17,9 follow per 1.000 (rata-rata 4,7). Post 20 Nov diikuti 11 chat dalam 3 hari, biasanya sekitar 3"),
        ("Hal yang tidak pernah kita bilang ke Ayah atau Ibu",
         "Post kita untuk para ayah: 15,7. Di Riliv, post serupa mendapat komentar terbanyak. Momen: Hari Ayah 12 Nov, Hari Ibu 22 Des"),
        ("Ekspektasi keluarga dan pilihan karier atau jurusan",
         "Topik ini menyambung ke karier, yang sudah terbukti berhasil. Post pertanyaan karier saat Lebaran: 5,6. Cocok untuk Ramadan dan Lebaran Q1 2027"),
        ("Uji dulu: remaja dari sisi kakak atau orang tua muda", "Baru ada 1 post: 5,6 follow per 1.000 dari 360 jangkauan")]
for i, (h, ev) in enumerate(grow):
    text(s, 0.85, 2.5 + i * 0.8, 5.5, 0.78, [[(h, {"bold": True, "size": 12.5})], [(ev, {"size": 10.5, "color": MUTED})]], color=INK, space=2)
text(s, 0.85, 5.72, 5.5, 0.5, [[("Kurangi di feed: ", {"bold": True, "color": TERRA}),
     ("tips untuk orang tua anak kecil (pensil, screen time, menjadi bapak): 0 follow di 4 post. Pindahkan ke stories, materi sekolah, atau iklan usia 35 sampai 44.", {})]],
     size=10.5, color=INK)
text(s, 7.0, 2.45, 1.5, 0.6, "2,0x", size=28, color=BLUE_D, font=HEAD, bold=True)
text(s, 8.45, 2.5, 4.1, 0.6, "chat setelah post harga diri & emosi pada biaya iklan yang setara (66 post), satu-satunya topik dengan bukti kuat",
     size=10.5, color=INK)
text(s, 7.0, 3.25, 5.5, 1.3, [[("•  " + t, {})] for t in ["Membandingkan diri dan merasa insecure", "Cemas dan overthinking",
     "Lelah yang terasa di badan: lambung, susah tidur", "Sesi pertama nggak nyaman? Itu wajar"]] +
     [[("Tutup dengan ajakan bercerita, dan simpan tawaran harga untuk iklan.", {"italic": True, "color": MUTED, "size": 10.5})]], size=12.5, color=INK, space=3)
text(s, 7.0, 4.7, 5.5, 0.9, [[("Tawaran sesi tetap lewat iklan. ", {"bold": True}),
     ("24 dari 31 DM yang menanyakan konseling masuk Agustus sampai Oktober, setelah iklan wajah psikolog berjalan, dan 17 di antaranya lewat iklan click-to-message.", {})]],
     size=10.5, color=INK)
text(s, 7.0, 5.72, 5.5, 0.5, [[("Kita serahkan ke pesaing: ", {"bold": True, "color": BLUE_D}),
     ("cinta & pasangan, chat hanya 0,3x. Ibunda dan Riliv menjual konseling pasangan.", {})]], size=10.5, color=INK)
box(s, 0.6, 6.35, 12.15, 0.5, "F3E6E1")
text(s, 0.8, 6.43, 11.8, 0.4, [[("Celah data: ", {"bold": True, "color": TERRA}),
     ("tracker konseling belum mencatat keluhan utama, jadi kita belum tahu topik mana yang berakhir di sesi berbayar. Usul: admin menambah kolom keluhan utama mulai Januari.", {})]],
     size=10.5, color=INK)
source(s, "Post Jul 2025 sampai Nov 2026; follow per 1.000 jangkauan organik. Chat = DM calon klien + rekap leads. Pesaing: 20 post terbaru @ibunda.id dan @riliv, diakses 25 Nov 2026 (jumlah like).")
notes(s, "Tim bertanya topik apa yang bisa diperbanyak untuk anak dan orang tua, dan topik apa yang membawa konseling. "
         "Untuk anak dan orang tua, post kita terbelah dua. Post yang ditulis dari sisi anak yang sudah dewasa berhasil: versi kecilmu 33,8 follow per 1.000, rindu masa kecil 17,9, dan pertanyaan untuk para ayah 15,7, padahal rata-rata akun 4,7. "
         "Post berisi tips untuk orang tua anak kecil, seperti anak 4 tahun yang sulit memegang pensil, batas media sosial anak, dan menjadi bapak, mendapat 0 follow. "
         "Alasannya ada di data audiens: 50% follower berusia 25 sampai 34 tahun dan 22% berusia 18 sampai 24 tahun, sedangkan usia 35 sampai 44 hanya sekitar 19%. "
         "Pola yang sama terlihat di Riliv. Post tentang hal yang jarang kita sampaikan ke Ayah mendapat komentar terbanyak, sedangkan saran pembagian peran rumah tangga hanya 65 like. "
         "Untuk konseling, topik harga diri dan emosi membawa chat 2,0x saat belanja iklan disamakan dan tetap kuat setelah koreksi uji berganda (q 0,03). "
         "Topik anak dan orang tua tampak 2,1x, tetapi baru 5 post dengan rentang 0,5x sampai 9,4x, jadi belum bisa disimpulkan. Cinta dan pasangan hanya 0,3x. Selain itu, pertanyaan konseling di DM naik setelah iklan wajah psikolog dimulai Agustus. Karena itu konten organik bertugas membuka percakapan, sedangkan tawaran sesi tetap lewat iklan. "
         "Yang belum kita ketahui adalah masalah apa yang akhirnya dibayar. Calon klien jarang menceritakan masalahnya di DM (median 7 kata, kebanyakan soal harga dan jadwal), dan tracker konseling hanya mencatat jenis layanan. "
         "Bila admin menambah kolom keluhan utama, misalnya karier, cemas, keluarga, hubungan, atau anak, pertanyaan ini bisa dijawab setelah satu kuartal. "
         "Semua angka di slide ini berasal dari sedikit post, jadi perlakukan sebagai topik uji Q1 2027 dengan 15 sampai 20 post per topik.")

# --- Content team: weekly rhythm (synthesis of the strongest findings)
s = slide()
title(s, "Satu minggu konten 2027: empat slot feed, masing-masing dengan satu tugas",
      "Pola ini merangkum temuan terkuat 2026 menjadi empat slot feed per minggu. Burnout dan anak naik dari 10% menjadi seperempat post feed, karier tetap seperempat")
hdr = ["Slot", "Format", "Topik dan kalimat pertama", "Tujuan", "Cek 48 jam"]
xs, ws = [0.6, 1.75, 3.6, 8.45, 10.35], [1.1, 1.8, 4.8, 1.85, 2.4]
for x, w, h in zip(xs, ws, hdr): text(s, x, 1.8, w, 0.3, h, size=11, color=MUTED, bold=True)
rows = [("1", "Reel pendek", "Bingung arah karier: beda jurusan, salah jurusan, kerja pertama. Buka dengan situasi pembaca", "Follow", "≥ 6 follow per 1.000", TERRA),
        ("2", "Reel pendek", "Burnout kerja, atau anak & orang tua, dua kali sebulan dibawakan psikolog. Buka dengan perasaan: capek, takut, bingung", "Follow", "≥ 6 follow per 1.000", TERRA),
        ("3", "Carousel", "Edukasi emosi & harga diri yang mengajari langkah kecil, supaya disimpan dan dibaca lagi", "Save", "≥ 5,4 save per 1.000", CREAM_D),
        ("4", "Carousel atau gambar", "Harga diri & emosi atau cemas, caption panjang yang ditutup ajakan bercerita", "Chat", "Chat 3 hari + kode WA", BLUE)]
for i, (n, f, t, goal, chk, col) in enumerate(rows):
    y = 2.2 + i * 0.86
    box(s, 0.6, y, 12.15, 0.76, CREAM_L if i % 2 == 0 else WHITE, line=CREAM)
    text(s, xs[0] + 0.25, y + 0.1, 0.6, 0.6, n, size=22, color=DEEP, font=HEAD, bold=True)
    text(s, xs[1], y + 0.12, ws[1] - 0.1, 0.6, f, size=12, color=INK, bold=True)
    text(s, xs[2], y + 0.12, ws[2] - 0.15, 0.6, t, size=12, color=INK)
    pill(s, xs[3], y + 0.2, goal, col, INK if col == CREAM_D else WHITE, w=1.6)
    text(s, xs[4], y + 0.14, ws[4], 0.5, chk, size=12, color=DEEP, bold=True)
box(s, 0.6, 5.7, 3.95, 1.15, WHITE, line=CREAM)
text(s, 0.85, 5.78, 3.55, 1.0, [[("Setiap hari: stories", {"bold": True, "color": DEEP})],
     "Tanya-jawab, polling, info event, tawaran layanan, dan link WA berkode"], size=12, space=3)
box(s, 4.7, 5.7, 3.95, 1.15, WHITE, line=CREAM)
text(s, 4.95, 5.78, 3.55, 1.0, [[("Sebulan sekali", {"bold": True, "color": DEEP})],
     "1 post dampak program B2B, dan 1 slot diganti topik uji dari daftar topik baru"], size=12, space=3)
box(s, 8.8, 5.7, 3.95, 1.15, "F3E6E1")
text(s, 9.05, 5.78, 3.55, 1.0, [[("Keluar dari feed", {"bold": True, "color": TERRA})],
     "Pengumuman di kalimat pertama, salam dan ucapan, jualan, cinta & pasangan"], size=12, space=3)
source(s, "Ambang 48 jam: rata-rata akun 4,6 follow dan 5,4 save per 1.000 jangkauan organik. Slot 4: topik harga diri & emosi diikuti chat 2,0x saat iklan disamakan (chat = DM + rekap leads).")
notes(s, "Templat kalender mingguan ini memakai empat slot feed per minggu, jumlah yang sudah mendekati rata-rata 2026 (sekitar 4 post per minggu). Jumlah itu tidak boleh turun di bawah 3 post seperti pada April 2026. "
         "Slot 1 dan 2 adalah reels, karena reels membawa 3,2x follow carousel walaupun jangkauannya disamakan. Topik kedua slot itu diambil dari dua kelompok yang paling kuat untuk follow: kebingungan arah karier serta burnout dan anak. "
         "Slot 3 menjaga carousel edukasi yang disimpan pembaca, karena save adalah satu-satunya engagement yang bergerak bersama follow. "
         "Slot 2 kini dinilai dari follow saja, karena setelah DM ikut dihitung chat setelah post burnout setara hari biasa. "
         "Slot 4 khusus untuk chat: topik harga diri dan emosi atau rasa cemas, dengan caption panjang yang mengajak bercerita. Topik ini diikuti chat 2,0x saat iklan disamakan, dan hari tayangnya bebas. "
         "Info event dan tawaran layanan tetap jalan, tetapi lewat stories dan kalimat kedua caption. Sebulan sekali satu slot dipakai untuk menguji topik baru agar daftar topik kita terus bertambah.")

# --- Content team: post brief and the 48-hour check
s = slide()
title(s, "Isi brief sebelum produksi, lalu putuskan langkahnya 48 jam setelah tayang",
      "Hasil satu post tidak bisa ditebak dari topik atau format saja. Karena itu, tim konten memakai brief yang sama untuk setiap post, lalu memutuskan langkah berikutnya dari angka 48 jam pertama")
box(s, 0.6, 1.8, 6.3, 4.95, CREAM_L)
text(s, 0.9, 1.95, 5.8, 0.4, "Sebelum produksi: enam isian brief", size=17, color=DEEP, font=HEAD, bold=True)
brief = [("Tujuan", "pilih satu: follow, save, atau chat"),
         ("Topik", "dari kotak ‘perbesar’ atau ‘pakai untuk follow/chat’ di peta topik"),
         ("Kalimat pertama", "maksimal 125 karakter, langsung ke situasi atau perasaan pembaca"),
         ("Kata kunci", "pakai: bingung arah, beda jurusan, burnout, cemas, cerita. Di post follow hindari sesi, komunitas, selamat"),
         ("Info dan jualan", "di kalimat kedua atau di stories, tidak di kalimat pertama"),
         ("Penutup", "satu ajakan saja: tulis di komentar, simpan, atau chat lewat link WA berkode")]
for i, (k, v) in enumerate(brief):
    y = 2.5 + i * 0.7
    text(s, 0.9, y, 1.75, 0.65, k, size=12, color=DEEP, bold=True)
    text(s, 2.65, y, 4.1, 0.68, v, size=12, color=INK)
text(s, 7.2, 1.8, 5.5, 0.4, "48 jam setelah tayang: cek di Meta Business Suite", size=17, color=DEEP, font=HEAD, bold=True)
dec = [(TERRA, WHITE, "ULANGI DAN BOOST", "Reel ≥ 6 follow per 1.000", "Buat versi kedua dari topiknya. Reel ini boleh di-boost dengan tujuan Follow."),
       (BLUE, WHITE, "JADIKAN SERI", "Save ≥ 5,4 per 1.000", "Topiknya dibuat seri atau diubah menjadi reel."),
       ("EFE6DD", INK, "CATAT, JANGAN BOOST", "Di bawah kedua ambang", "Ganti kalimat pertama di versi berikutnya sebelum mengganti topik. Share tinggi tanpa follow tidak dihitung berhasil.")]
for i, (fill, col, tag, cond, act) in enumerate(dec):
    y = 2.35 + i * 1.47
    box(s, 7.2, y, 5.55, 1.33, fill)
    text(s, 7.45, y + 0.12, 5.1, 0.3, tag, size=11, color=col, bold=True)
    text(s, 7.45, y + 0.4, 5.1, 0.35, cond, size=15, color=col, font=HEAD, bold=True)
    text(s, 7.45, y + 0.78, 5.1, 0.55, act, size=11.5, color=col)
source(s, "Rata-rata akun: 4,6 follow dan 5,4 save per 1.000 jangkauan organik. Post chat dinilai dari chat 3 hari dan kode kampanye, karena follow bukan tugasnya.")
notes(s, "Model statistik kita tidak dapat memperkirakan follow atau save satu post dari kategori kontennya saja. Perbedaan antarpost lebih banyak ditentukan eksekusi, terutama kalimat pertama dan visual. "
         "Karena itu cara kerja yang paling berguna adalah brief yang sama untuk setiap post, lalu keputusan cepat dari angka 48 jam pertama. "
         "Isian brief itu diambil dari temuan yang paling kuat, yaitu satu tujuan per post, topik dari peta, kalimat pertama yang langsung ke situasi pembaca, kata yang searah dengan follow dan chat, dan jualan di luar kalimat pertama. "
         "Setelah 48 jam, reel yang sudah di atas 6 follow per 1.000 diulang dan boleh di-boost, post dengan save tinggi dijadikan seri, dan post yang lemah dicatat tanpa boost. "
         "Share yang tinggi tanpa follow tidak dianggap berhasil, karena di data kita share bergerak berlawanan dengan follow. "
         "Usulannya, hasil 48 jam dibahas 30 menit setiap Senin oleh tim konten.")

# ---------------------------------------------------------------- Section 4: Cheap followers & balance
divider("04", "Dari mana follower dan chat yang paling murah?", "Follower dari konten organik, chat dari iklan kecil yang diukur sampai sesi berbayar")

s = slide()
title(s, "Follower organik tanpa biaya, sedangkan follower dari boost paling mahal",
      "Pada jangkauan yang setara, post yang di-boost hanya membawa sepertiga follow post organik. Total belanja iklan 2026 sebesar Rp10,45 juta")
cards = [("Rp0", "per follow organik: 984 follow (52%)\ndatang tanpa biaya iklan", BLUE),
         ("Rp4.150", "per follower 2026 yang bertahan (2.517),\ntermasuk belanja iklan chat", DEEP),
         ("Rp11.600", "per follow dari boost (batas atas),\nhampir 3x biaya rata-rata", TERRA)]
for i, (big, lab, col) in enumerate(cards):
    x = 0.6 + i * 4.1
    box(s, x, 1.85, 3.85, 2.3, CREAM_L)
    num(s, x + 0.3, 2.05, 3.3, big, lab, color=col, size=40)
box(s, 0.6, 4.45, 12.15, 2.25, WHITE, line=CREAM)
text(s, 0.9, 4.65, 7, 0.5, [[("0,36x", {"size": 40, "bold": True, "color": TERRA, "font": HEAD})]])
text(s, 0.9, 5.5, 5.5, 1.1, "Dengan jangkauan yang sama, post yang di-boost hanya mendatangkan sepertiga follow post organik.", size=15)
conf(s, 0.9, 6.35, True)
img(s, "c9_cost", 6.6, 4.55, 6.0, 2.1)
source(s, "Dibandingkan pada jangkauan yang setara; angka sebenarnya kemungkinan antara 0,20x dan 0,67x. Biaya per boost = seluruh belanja iklan, termasuk iklan chat, dibagi follow dari post boost (batas atas). Penanda boost reels dan carousel masih perkiraan.")
notes(s, "Karena itu anggaran iklan sebaiknya tidak dipakai untuk membeli follower. Anggaran itu lebih cocok untuk chat, asalkan hasilnya diukur sampai sesi berbayar. Belanja iklan 2026 sebesar Rp10,45 juta.")

s = slide()
title(s, "Feed untuk follower, iklan untuk chat, stories untuk membangun kedekatan",
      "Setiap saluran dinilai dengan satu ukuran. Iklan chat dihentikan bila tidak menghasilkan sesi berbayar, karena tidak satu pun dari 10 klien Oktober sampai November datang dari Instagram")
cols = [("Feed organik", "Tugas: follower · 52% follow 2026", ["2 sampai 3 reels per minggu", "Topik: burnout, karier, anak", "Caption mengajari atau mengajak cerita", "Tanpa jualan di caption"], "Ukuran: follow per 1.000 jangkauan ≥ 6", TERRA),
        ("Iklan kecil", "Tugas: chat · Rp24 sampai 28rb per chat di S2", ["Wajah psikolog + tawaran sesi", "Kode kampanye di link WhatsApp", "Anggaran tetap per bulan", "Stop bila tidak ada sesi berbayar"], "Ukuran: biaya per sesi berbayar", BLUE),
        ("Stories", "Tugas: kedekatan · 45 balasan DM", ["Tanya-jawab, polling, balas DM", "Tawaran layanan diletakkan di sini", "Hanya 1% dari jangkauan feed adalah follower kita", "Stories menjangkau mereka"], "Ukuran: balasan DM dan klik link", DEEP)]
for i, (h, t, lines, m, col) in enumerate(cols):
    x = 0.6 + i * 4.1
    box(s, x, 1.85, 3.85, 4.85, CREAM_L)
    c = box(s, x, 1.85, 3.85, 1.15, col)
    text(s, x + 0.3, 1.98, 3.3, 0.45, h, size=20, color=WHITE, font=HEAD, bold=True)
    text(s, x + 0.3, 2.5, 3.3, 0.4, t, size=14, color=WHITE)
    text(s, x + 0.3, 3.25, 3.3, 2.4, lines, size=15, color=INK, space=8)
    text(s, x + 0.3, 5.95, 3.3, 0.6, m, size=13, color=col, bold=True)
source(s, "Catatan: di Okt sampai Nov 2026, 0 dari 10 klien konseling berbayar berasal dari Instagram (7 dari teman/relasi). Iklan chat baru dianggap berhasil bila terbukti menghasilkan pembayaran.")
notes(s, "Feed dinilai dari follower dan iklan dinilai dari sesi berbayar, sehingga tidak ada saluran yang dibebani dua target sekaligus.")

# ---------------------------------------------------------------- Section 5: Boost
divider("05", "Kapan uang boost layak dipakai?", "Hanya untuk post yang sudah berhasil secara organik. ROAS follower dan ROAS chat diukur terpisah")

s = slide()
title(s, "31 dari 37 post yang di-boost tetap di bawah rata-rata follow organik",
      "Boost hanya memperluas post yang sudah kuat, seperti reel Januari dengan 102 follow dari 8.390 jangkauan. Post yang lemah tetap lemah setelah di-boost")
img(s, "c8_boost", 0.6, 1.75, 6.1, 4.85)
example(s, 7.0, 1.8, 2.8, 4.9, True, "Reel boost · Jan 2026", "Siapa pun bisa tersenyum di luar, tapi menyimpan luka di dalam…",
        "8.390 jangkauan · 102 follow", "Reel yang kuat: boost memperluasnya.", "12")
example(s, 9.95, 1.8, 2.8, 4.9, False, "Carousel boost · Jun 2026", "Di titik ini, pernah gak memikirkan kembali cita-cita…",
        "11.724 jangkauan · 2 follow", "Jangkauan besar, tidak ada alasan untuk follow.", "0,2")
source(s, "Setiap titik = satu post, di bawah garis = follow lebih sedikit dari rata-rata organik. Penanda boost: gambar dari data unduhan Instagram (jangkauan total ≥ 2x organik); reels/carousel dari jangkauan ≥ 5.000.")
notes(s, "Boost berhasil ketika post-nya sudah bagus secara organik dan berformat reel, seperti reel Januari yang mendapat 102 follow dari 8.390 jangkauan. Hanya 6 dari 37 post boost yang di atas rata-rata organik.")

s = slide()
title(s, "Boost hanya reel yang dalam 48 jam sudah ≥ 6 follow per 1.000",
      "Usulan untuk 2027: hentikan iklan yang setelah 3 hari masih di atas Rp5.000 per follow, dan nilai iklan chat dari pendapatan sesi. Ambang ditinjau setelah 3 bulan data")
blocks = [("HENTIKAN", TERRA, ["Boost post acara dan ucapan untuk follower", "Boost gambar tunggal dan carousel tanpa bukti organik",
                               "Iklan yang setelah 3 hari berjalan masih di atas Rp5.000 per follow"]),
          ("PERBESAR", BLUE, ["Boost reel yang dalam 48 jam organik sudah ≥ 6 follow per 1.000",
                              "Iklan chat wajah psikolog dengan tawaran sesi", "Satu tujuan iklan per post: Follow atau Pesan, tidak keduanya"]),
          ("UJI DULU", CREAM_D, ["Iklan chat topik anak & orang tua", "Stories berbayar untuk tanya-jawab psikolog",
                                 "Konten karier untuk Career Compass"])]
for i, (h, col, lines) in enumerate(blocks):
    x = 0.6 + i * 4.1
    box(s, x, 1.85, 3.85, 3.35, CREAM_L)
    pill(s, x + 0.3, 2.07, h, col, WHITE if col != CREAM_D else INK)
    text(s, x + 0.3, 2.6, 3.3, 2.5, lines, size=15, color=INK, space=8)
box(s, 0.6, 5.4, 12.15, 1.35, WHITE, line=CREAM)
text(s, 0.9, 5.55, 5.6, 1.1, [[("Biaya per follower yang bertahan: Rp2.600", {"bold": True, "color": DEEP, "size": 16})],
                             "Belanja iklan dibagi follower yang bertahan. Target ≤ Rp3.000, dan S2 2026 sudah Rp2.600."], size=14, space=4)
text(s, 6.9, 5.55, 5.6, 1.1, [[("ROAS chat: belum bisa diukur", {"bold": True, "color": DEEP, "size": 16})],
                             "Pendapatan sesi dari chat iklan dibagi belanja iklan chat. Minimal 1,7x."], size=14, space=4)
source(s, "Ambang Rp5.000 dan 6 per 1.000 adalah usulan dari data 2026 dan akan disesuaikan setelah data baru masuk.")
notes(s, "ROAS chat belum bisa dihitung karena chat belum terhubung ke pembayaran. Untuk menghitungnya, setiap link WhatsApp perlu kode kampanye dan admin perlu mencatat sesi berbayar per chat.")

# ---------------------------------------------------------------- Section 6: B2B
divider("06", "Bagaimana menilai konten B2B?", "Dari pertanyaan pembeli yang masuk, karena pembeli B2B jarang menekan tombol follow")

s = slide()
title(s, "Konten B2B hanya 0,4 follow per 1.000, dan angka itu wajar",
      "Pembeli B2B membuka profil untuk menilai rekam jejak. Ukur dari pertanyaan B2B yang masuk, dan sebut nama klien hanya dengan izin tertulis")
box(s, 0.6, 1.85, 4.0, 4.85, CREAM_L)
num(s, 0.9, 2.1, 3.4, "0,4", "follow per 1.000 jangkauan untuk post B2B & institusi (4 post di 2026)", color=MID, size=44)
text(s, 0.9, 3.95, 3.4, 2.6, "Angka ini wajar, karena pembeli B2B (HR, regulator, bank) membuka profil kita untuk menilai rekam jejak dan jarang menekan follow.",
     size=14, color=INK)
dos = ["Ceritakan dampak: jumlah peserta, perubahan yang terukur, kutipan peserta (dengan izin)",
       "Sebut jenis programnya. Nama klien hanya dengan izin tertulis",
       "Satu format tetap: “Program X untuk lembaga keuangan”, 1 post per bulan",
       "Ukur lewat pertanyaan B2B yang masuk dan dibagikan ke LinkedIn"]
donts = ["Foto seremonial dan ucapan terima kasih (follow 0,25x)",
         "Klaim “dekat dengan” lembaga tertentu",
         "Boost konten B2B untuk mengejar follower"]
box(s, 4.85, 1.85, 4.0, 4.85, WHITE, line=CREAM)
pill(s, 5.15, 2.05, "LAKUKAN", BLUE)
text(s, 5.15, 2.55, 3.45, 4.0, dos, size=14, space=10)
box(s, 9.1, 1.85, 3.65, 4.85, "F3E6E1")
pill(s, 9.4, 2.05, "HINDARI", TERRA)
text(s, 9.4, 2.55, 3.1, 4.0, donts, size=14, space=10)
source(s, "Post rekrutmen juga punya tugas sendiri: follower-nya adalah pencari kerja, jadi biayanya dihitung sebagai biaya HR.")
notes(s, "Saat menawarkan layanan B2B, yang kita jual adalah rekam jejak menjalankan program rancangan regulator dengan rapi. Hindari kesan dekat dengan lembaga tertentu, dan jangan sebut nama klien tanpa izin tertulis.")

# ---------------------------------------------------------------- Forecast 2027 (forecast_2027.py -> deck/forecast_2027.json)
import json as _json
FC = _json.loads((OUT.parent / "forecast_2027.json").read_text())
_A, _B = FC["result"]["A"], FC["result"]["B"]
th = lambda v: f"{v:,.0f}".replace(",", ".")
divider("07", "Proyeksi 2027 dengan anggaran iklan Rp20 juta", "Q1 dipakai untuk menutup kebocoran chat sampai bayar. Anggaran S2 hanya naik bila konversinya terbukti")

s = slide()
title(s, f"Bila gerbang Q1 lolos, akhir 2027 ada ±{th(round(_A['year']['end_followers'][1], -2))} follower dan ±{th(round(_A['year']['chats'][1], -1))} chat",
      f"Garis = nilai tengah dari 5.000 simulasi, pita = rentang P10 sampai P90. Rencana A memakai Rp20 juta, rencana B tetap Rp1 juta per bulan (Rp11 juta) karena konversi tidak membaik")
img(s, "c20_forecast", 0.6, 1.7, 12.1, 4.3)
for i, (sc, col, lab, R_) in enumerate([("A", TERRA, "Rencana A · gerbang lolos · Rp20 jt", _A), ("B", BLUE, "Rencana B · gerbang gagal · Rp11 jt", _B)]):
    x = 0.6 + i * 6.15
    box(s, x, 6.08, 5.95, 0.8, CREAM_L)
    text(s, x + 0.2, 6.1, 5.6, 0.78, [[(lab, {"bold": True, "color": col, "size": 12})],
         [(f"{th(R_['year']['kept'][1])} follower baru bertahan · {th(R_['year']['chats'][1])} chat · {th(R_['year']['clients'][1])} klien berbayar setahun", {"size": 12.5, "bold": True})]],
         size=12, color=INK, space=2, anchor=MSO_ANCHOR.MIDDLE)
source(s, "Catatan: rencana ini masih per tahun dan per semester, dan nanti perlu dipecah per kuartal. Anggaran iklan tidak dinaikkan bila konversi tidak terjadi.", color=TERRA)
notes(s, f"Slide ini menjawab berapa follower dan lead yang bisa kita harapkan di 2027. Angka yang ditampilkan adalah nilai tengah, dan pitanya menunjukkan rentang yang masuk akal. "
         f"Rencana A menghasilkan sekitar {th(_A['year']['kept'][1])} follower baru yang bertahan (rentang {th(_A['year']['kept'][0])} sampai {th(_A['year']['kept'][2])}), {th(_A['year']['chats'][1])} chat, dan {th(_A['year']['clients'][1])} klien berbayar. "
         f"Rencana B menghasilkan {th(_B['year']['kept'][1])} follower, {th(_B['year']['chats'][1])} chat, dan {th(_B['year']['clients'][1])} klien. Sebagai pembanding, 2026 (Jan sampai Nov) menghasilkan 2.517 follower bertahan dan 16 klien berbayar. "
         "Selisih follower antara A dan B kecil karena sebagian besar follower datang dari reels organik, yang sama di kedua rencana. Selisih besarnya ada di klien berbayar, dan itu bergantung pada perbaikan alur di Q1. "
         f"Model ini cenderung konservatif: dengan input Jul sampai Okt 2026, model memperkirakan {FC['backtest']['model_kept_per_month']} follower bertahan per bulan, sedangkan aktualnya {FC['backtest']['actual_kept_per_month']}.")

s = slide()
_g = _A["gate"]; _b = FC["inputs"]["baseline_lead_to_paid"]; _t = FC["inputs"]["target_lead_to_paid"]
pct = lambda v: f"{v*100:.0f}%" if v >= 0.1 else f"{v*100:.1f}%".replace(".", ",")
title(s, f"Q1 menutup kebocoran: lead ke klien berbayar dari {pct(_b)} menjadi {pct(_t)}",
      "Kebocoran terbesar ada di chat iklan: hanya 1 dari 20 yang mengisi formulir, dan 125 dari 194 penanya DM diam setelah menerima link")
f = FC["inputs"]["funnel"]
steps = [("Chat iklan → formulir", f["forms_ad"] / f["chats_ad"], f["forms_ad"] / f["chats_ad"] * FC["plan"]["fix"]["form_ad"], "Skrip balasan baku, tindak lanjut ≤ 24 jam, link formulir dikirim di WhatsApp"),
         ("Chat lain → formulir", f["forms_nonad"] / f["chats_nonad"], f["forms_nonad"] / f["chats_nonad"] * FC["plan"]["fix"]["form_nonad"], "Formulir lebih pendek, admin menawarkan bantuan mengisi"),
         ("Formulir → bayar", f["paid"] / f["registered"], f["paid"] / f["registered"] * FC["plan"]["fix"]["paid"], "Jadwal ditawarkan di chat yang sama, pengingat bayar H-1 dan H+1")]
text(s, 0.6, 1.8, 7.2, 0.35, "Tiga titik yang diperbaiki di Januari sampai Maret", size=14, color=DEEP, bold=True)
for i, (h, a, b, how) in enumerate(steps):
    y = 2.25 + i * 1.45
    box(s, 0.6, y, 7.2, 1.3, CREAM_L)
    text(s, 0.85, y + 0.12, 3.0, 0.4, h, size=15, color=DEEP, bold=True)
    text(s, 0.85, y + 0.5, 3.0, 0.7, how, size=11.5, color=INK)
    text(s, 4.0, y + 0.18, 1.5, 0.6, pct(a), size=28, color=MUTED, font=HEAD, bold=True, align=PP_ALIGN.RIGHT)
    text(s, 5.55, y + 0.25, 0.5, 0.5, "→", size=24, color=MUTED, align=PP_ALIGN.CENTER)
    text(s, 6.05, y + 0.18, 1.6, 0.6, pct(b), size=28, color=TERRA, font=HEAD, bold=True)
    text(s, 4.0, y + 0.82, 3.6, 0.3, "2026 (Agu sampai Nov)  ·  target akhir Maret", size=10, color=MUTED, align=PP_ALIGN.CENTER)
box(s, 8.1, 1.8, 4.65, 4.95, DEEP)
text(s, 8.35, 1.95, 4.2, 0.4, "GERBANG AKHIR MARET", size=13, color=LIGHT, bold=True)
text(s, 8.35, 2.35, 4.2, 0.9, "Anggaran Q2 dan S2 diputuskan di sini", size=19, color=WHITE, font=HEAD, bold=True)
gates = [f"Lead → klien berbayar di Maret ≥ 2,5x 2026 ({pct(_t)})", "ROAS iklan chat Feb sampai Mar ≥ 1,7x", "≥ 90% chat tercatat sampai hasil akhir"]
text(s, 8.35, 3.3, 4.2, 1.6, [[("✓  ", {"color": LIGHT, "bold": True}), (g, {})] for g in gates], size=13, color=CREAM_L, space=6)
text(s, 8.35, 4.85, 4.2, 1.8, [[("Lolos: ", {"bold": True, "color": WHITE}), ("Q2 Rp2 juta, S2 naik ke Rp2,5 juta per bulan.", {})],
                              [("Gagal: ", {"bold": True, "color": WHITE}), ("anggaran tetap Rp1 juta per bulan. Alur diperbaiki lagi dan dicek akhir Juni.", {})],
                              [(f"Bila perbaikan dijalankan, simulasi memberi peluang lolos sekitar {round(_g['p_both']*100)}%.", {"italic": True, "size": 11.5})]],
     size=12.5, color=CREAM_L, space=5)
source(s, f"Garis dasar: {f['paid']} klien berbayar dari {f['chats_ad'] + f['chats_nonad']} chat tercatat, Agu sampai Nov 2026. Kelipatan diukur pada campuran sumber 2026 supaya tidak turun hanya karena porsi chat iklan naik. ROAS memakai harga sesi Rp500 ribu x 1,13 sesi per klien.")
notes(s, "Kita sengaja tidak menaikkan anggaran di awal tahun. Iklan chat 2026 murah, tetapi chat dari iklan hampir tidak menjadi klien. Menambah uang sebelum alurnya diperbaiki hanya memperbesar kebocoran. "
         "Target 2,5x dipecah ke tiga titik. Perbaikan terbesar ada di chat iklan, karena kebocorannya memang di situ: chat lain sudah mengisi formulir 27%, sedangkan chat iklan hanya 4,9%. "
         f"Peluang lolos sekitar {round(_g['p_both']*100)}% berasal dari simulasi yang menganggap perbaikan bisa terwujud 75% sampai 115% dari rencana. "
         f"Kelipatan Maret sendiri lolos di {round(_g['p_mult_ok']*100)}% simulasi, sedangkan ROAS lebih goyah ({round(_g['p_roas_ok']*100)}%) karena Februari dan Maret hanya menghasilkan sekitar lima klien dari iklan. "
         "Bila kelipatan lolos tetapi ROAS hampir lolos, keputusan S2 boleh menunggu data April sampai Juni. Aturan 1,7x memakai harga sesi, belum bagian TJ sebesar 40%.")

s = slide()
title(s, "Porsi per bulan: reels naik ke 60%, iklan dibagi chat dan boost reel",
      "Reels membawa 3,2x follow carousel pada jangkauan yang sama, tetapi baru 21% post 2026. Porsinya dinaikkan bertahap sesuai kemampuan produksi tim")
img(s, "c21_format_budget", 0.6, 1.75, 12.1, 4.0)
rowsF = [("Q1 · Jan sampai Mar", "Reels 40 sampai 50%, carousel 40 sampai 50%, gambar 10%", "Rp1 jt/bln: chat 70%, boost 30%"),
         ("Q2 · Apr sampai Jun", "Reels 55%, carousel 40%, gambar 5%", "Rp0,67 jt/bln: chat 50%, boost 50%"),
         ("S2 · Jul sampai Des", "Reels 60%, carousel 35%, gambar 5%", "Rp2,5 jt/bln bila lolos (B: Rp1 jt): chat 60%, boost 40%")]
for i, (q, fm, ad) in enumerate(rowsF):
    x = 0.6 + i * 4.1
    box(s, x, 5.85, 3.95, 1.0, CREAM_L)
    text(s, x + 0.2, 5.9, 3.6, 0.95, [[(q, {"bold": True, "color": DEEP})], fm, [(ad, {"color": BLUE_D})]], size=11, color=INK, space=1)
notes(s, "Jumlah post tetap sekitar 20 per bulan, sama dengan September sampai Oktober 2026. Yang berubah adalah komposisinya. "
         "Reels naik dari 8 di Januari ke 12 per bulan mulai Juli, atau sekitar 3 per minggu. Carousel tetap dipakai untuk konten edukasi yang banyak disimpan. Gambar tunggal disisakan untuk bukti B2B dan rekrutmen. "
         "Iklan dibagi dua dengan tugas berbeda. Iklan chat dinilai dari klien berbayar. Boost hanya untuk reel yang dalam 48 jam sudah membawa minimal 6 follow per 1.000 jangkauan. Stories tidak masuk hitungan follower: tugasnya kedekatan dan chat.")

s = slide()
title(s, "Porsi topik 2027: burnout dan karier di depan, anak diuji sampai 15%",
      "Porsi topik follower dihitung dari rasio follow setelah topik kecil ditarik ke rata-rata. Topik bertugas tetap mendapat porsi sesuai tugasnya")
img(s, "c22_topic_mix", 0.6, 1.75, 7.3, 4.6)
tp = {t["topic"]: t for t in FC["topics"]}
rr = lambda k: f"{tp[k]['rr']:.1f}x".replace(".", ",")
text(s, 8.25, 1.85, 4.5, 4.6, [[("Kenapa porsinya begini", {"bold": True, "color": DEEP, "size": 16, "font": HEAD})],
     [("Burnout ", {"bold": True}), (f"{rr('Work stress & burnout')} follow dibanding harga diri & emosi. Topik follower terkuat dengan data cukup.", {})],
     [("Karier & jurusan ", {"bold": True}), (f"{rr('Career & study direction')}, tetapi dijaga minimal 20% karena menjadi pintu ke Career Compass.", {})],
     [("Anak & orang tua ", {"bold": True}), (f"{rr('Parenting & child')} setelah ditarik (mentah 4,2x dari 6 post). Dibatasi 15% sampai datanya cukup.", {})],
     [("Kenalan psikolog ", {"bold": True}), ("10% untuk chat, terutama lewat iklan dan stories.", {})],
     [("Cinta & hubungan ", {"bold": True}), (f"{rr('Love & relationships')}, cukup 5%.", {})]], size=12.5, color=INK, space=7)
source(s, "Rasio = follow per 1.000 jangkauan dibanding topik harga diri & emosi, model binomial negatif 2026 dengan efek acak topik. Porsi ini untuk setahun; pembagian per kuartal menyusul.")
notes(s, "Porsi topik tidak diambil langsung dari peringkat follow, karena topik dengan sedikit post bisa tampak hebat hanya karena satu post yang kebetulan ramai. "
         "Model menarik setiap topik ke rata-rata sebanding dengan sedikitnya data. Anak & orang tua yang mentahnya 4,2x turun menjadi sekitar 2x, sedangkan harga diri & emosi yang punya 63 post hampir tidak bergeser. "
         "Setelah itu porsi dibagi sebanding dengan rasio tersebut dan dibatasi minimal dan maksimal, supaya feed tetap seimbang. Hasilnya sekitar 24% burnout, 20% karier, 16% harga diri & emosi, 15% anak & orang tua, 5% cinta & hubungan, dan 20% untuk topik yang punya tugas tetap.")

# ---------------------------------------------------------------- Close
s = slide(DEEP)
text(s, 0.6, 0.45, 12, 0.8, "Target 2027 dan tiga langkah pertama di bulan Januari", size=32, color=WHITE, font=HEAD, bold=True)
targets = [("±300", "follower baru bertahan per bulan di Q1\n2026: 229 per bulan"), ("≥ 40", "chat calon klien per bulan\n(DM + WA) 2026: ±30 per bulan"),
           ("2,5x", "lead → klien berbayar di Maret\n2026: 7,6%"), ("≥ 1,7x", "ROAS iklan chat Feb sampai Mar\n2026: belum terukur")]
for i, (b, l) in enumerate(targets):
    x = 0.6 + i * 3.1
    text(s, x, 1.55, 2.9, 0.8, b, size=40, color=CREAM_L, font=HEAD, bold=True)
    text(s, x, 2.4, 2.9, 0.8, l, size=14, color=CREAM)
acts = [("1", "Kalender konten Januari memakai empat slot mingguan, brief enam isian, dan rapat cek 48 jam setiap Senin", "Tim konten", "15 Des"),
        ("2", "Kode kampanye di semua link WhatsApp dan kode voucher Career Compass per event; lalu admin mencatat setiap chat sampai sesi berbayar", "Admin", "1 Jan"),
        ("3", "Gerbang akhir Maret memutuskan anggaran Q2 dan S2 (sheet Gerbang di TJ_Proyeksi_2027.xlsx). Anggaran tidak naik bila konversi tidak terjadi", "Pemegang iklan", "31 Mar")]
for i, (n, a, o, d) in enumerate(acts):
    y = 3.6 + i * 1.1
    box(s, 0.6, y, 12.15, 0.95, "6B2E1F")
    text(s, 0.85, y, 0.5, 0.95, n, size=24, color=LIGHT, font=HEAD, bold=True, anchor=MSO_ANCHOR.MIDDLE)
    text(s, 1.45, y, 7.9, 0.95, a, size=15, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
    text(s, 9.5, y, 1.9, 0.95, o, size=14, color=CREAM, anchor=MSO_ANCHOR.MIDDLE)
    text(s, 11.45, y, 1.1, 0.95, d, size=14, color=CREAM_L, bold=True, anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.RIGHT)
notes(s, "Target Q1 2027 dibandingkan langsung dengan rata-rata 2026 (Januari sampai November). Follower dan chat calon klien sama-sama naik sekitar 30% dengan belanja iklan yang sama, sekitar Rp1 juta per bulan. Dua target terakhir adalah syarat gerbang akhir Maret untuk menaikkan anggaran S2. "
         "Chat dihitung dari DM dan WhatsApp sekaligus. Angka 2026 sekitar 30 per bulan. Rekap leads lama hanya mencatat sekitar 10, karena DM tidak ikut masuk. "
         "Target klien berbayar dari Instagram baru bisa diukur setelah kode kampanye berjalan. Penanggung jawab dan tanggal masih usulan, silakan disesuaikan di rapat.")

# --- Machine vision: feed reels (vision.py). Numbers from vision.feed_models and the teardown, organic posts only
s = slide()
title(s, "Reel yang berhasil: psikolog kita bicara ke kamera sejak detik pertama",
      "Dari analisis visual otomatis pada 106 post feed, 9 dari 10 reel teratas menampilkan orang yang bicara ke kamera, sedangkan 7 dari 10 reel terbawah memakai klip pinjaman atau video suasana")
TOP = [("v_top_1", "26,3"), ("v_top_2", "26,1"), ("v_top_3", "22,6"), ("v_top_4", "12,7")]
BOT = [("v_bottom_1", "0 dari 632"), ("v_bottom_2", "0 dari 1.112"), ("v_bottom_3", "0 dari 524"), ("v_bottom_4", "0 dari 300")]
for row, (tag, fill, items, y) in enumerate([("BERHASIL", BLUE, TOP, 1.72), ("KURANG BERHASIL", TERRA, BOT, 4.32)]):
    pill(s, 0.6, y, tag, fill)
    for i, (name, lab) in enumerate(items):
        x = 0.6 + i * 1.22
        img(s, name, x, y + 0.38, 1.04, 1.85)
        text(s, x, y + 2.26, 1.15, 0.3, lab, size=10, color=BLUE_D if row == 0 else MID, bold=True)
text(s, 5.55, 1.72, 2.85, 2.6, [[("Pola reel teratas", {"bold": True, "color": BLUE_D, "size": 14, "font": HEAD})],
                               "Psikolog atau tamu kita sendiri menghadap kamera",
                               "Sudah bicara di detik pertama",
                               "Gambar tenang, sekitar satu potongan per 10 detik",
                               "2 sampai 12 kata di layar yang menyatakan klaim"], size=11.5, space=4)
text(s, 5.55, 4.32, 2.85, 2.4, [[("Pola reel terbawah", {"bold": True, "color": MID, "size": 14, "font": HEAD})],
                               "Klip kartun, selebritas, atau serial yang dipinjam",
                               "Video suasana dengan musik dan teks, tanpa suara di awal",
                               "Dua reel psikolog kita juga ada di sini, jadi wajah psikolog saja belum menjamin follow"], size=11.5, space=4)
cards = [("0", "follow dari 9 poster acara di feed, dan save hanya 0,08x kartu teks. Poster cocok untuk chat, tetapi tidak untuk follow", TERRA, WHITE),
         ("0,31x", "follow untuk reel yang baru bersuara setelah 3 detik (9 reel). Arahnya sudah terlihat, tetapi buktinya belum kuat", BLUE, WHITE),
         ("Sama", "wajah, jumlah kata di layar, dan kalimat tanya di layar tidak mengubah follow bila dibandingkan pada format dan topik yang sama", CREAM_D, INK)]
for i, (big, lab, fill, col) in enumerate(cards):
    y = 1.72 + i * 1.72
    box(s, 8.6, y, 4.15, 1.55, fill)
    text(s, 8.85, y + 0.22, 1.45, 0.8, big, size=28, color=col, font=HEAD, bold=True)
    text(s, 10.3, y + 0.2, 2.3, 1.25, lab, size=11.5, color=col)
source(s, "Angka di bawah gambar: follow per 1.000 jangkauan (rata-rata 6,2) atau follow dari jangkauan. 88 post organik: 54 reel dan 34 gambar. Carousel belum ikut karena unduhan Meta tidak mengaitkan slide dengan post-nya.")
notes(s, "Untuk slide ini, analisis visual otomatis membaca gambar dan video setiap post, lalu mencatat wajah, jumlah kata di layar, jenis tampilan, kecepatan potongan, dan detik pertama orang bicara. "
         "Hasil paling jelas datang dari perbandingan sepuluh reel organik terbaik dan terburuk. "
         "Di kelompok teratas hampir semuanya menampilkan psikolog atau tamu kita sendiri yang bicara ke kamera sejak detik pertama, dengan satu kalimat pendek di layar. "
         "Contohnya reel kerja beda jurusan dengan 51 follow dari 1.941 jangkauan, dan reel mindfulness dengan 40 follow dari 1.531. "
         "Di kelompok terbawah, tujuh dari sepuluh adalah klip kartun dari TikTok, potongan video selebritas atau serial, video suasana dengan musik, dan meme POV. "
         "Dua reel psikolog kita juga masuk kelompok ini, salah satunya reel ‘Kapan harus ke psikolog?’ dengan 0 follow dari 1.266 jangkauan. Jadi wajah psikolog perlu dipasangkan dengan topik yang kuat seperti karier atau burnout. "
         "Analisis ini belum dapat membedakan wajah psikolog kita dari wajah selebritas, sehingga fitur wajah saja tidak berbeda nyata. "
         "Dua angka yang bisa dipegang tim adalah poster acara, yang mendapat 0 follow dari 9 post, dan reel yang baru bersuara setelah 3 detik, yang follow-nya 0,31x. "
         "Angka kedua masih indikasi karena p sekitar 0,06. "
         "Sebagian besar reel terbawah tayang pada 2025, ketika jangkauan akun lebih rendah. Model sudah menyamakan semester, tetapi gambar contoh belum.")

# --- Machine vision: stories (vision.story_models, 897 stories since Jul 2025)
s = slide()
title(s, "Story pertama setiap hari membawa 60% kunjungan profil dari stories",
      "Ada 897 stories sejak Juli 2025 dalam 271 hari tayang. Pada urutan yang sama, wajah, teks, poster, dan ajakan klik tidak mengubah kunjungan profil, balasan, atau jumlah orang yang keluar")
bar(s, 0.6, 1.8, 3.9, 2.45, ["Story ke-1", "Story ke-2 dan 3", "Story ke-4 dst"], [6.3, 3.3, 1.0], [TERRA, LIGHT, CREAM_D],
    title_txt="Kunjungan profil per 1.000 tayangan", maxv=8)
bar(s, 0.6, 4.35, 3.9, 2.45, ["Story ke-1", "Story ke-2 dan 3", "Story ke-4 dst"], [0.78, 0.29, 0.18], [BLUE_D, BLUE, BLUE_L],
    fmt='0.00', title_txt="Balasan per 1.000 tayangan", maxv=1.0)
cards = [("PAKAI", TERRA, WHITE, "Isi terkuat di story pertama",
          "Story pertama membawa 294 dari 490 kunjungan profil dan 36 dari 62 balasan. Pakai pertanyaan atau perasaan dari post hari itu. Poster dan link diletakkan di story sesudahnya."),
         ("PERHATIKAN", BLUE, WHITE, "Hari dengan banyak story",
          "Story ke-4 dan seterusnya memakai 55% tayangan stories, tetapi hanya membawa 19% kunjungan profil. Pada 200 dari 271 hari, kita tayang 1 sampai 3 story, dan itu sudah cukup kecuali di hari acara."),
         ("HEMAT WAKTU", CREAM_L, INK, "Tampilan story tidak menentukan",
          "Wajah, jumlah kata, poster, kartu teks, dan ajakan klik tidak membuat perbedaan yang berarti. Waktu produksi lebih baik dipakai untuk reel.")]
for i, (tag, fill, col, head, body) in enumerate(cards):
    y = 1.8 + i * 1.68
    box(s, 4.85, y, 7.9, 1.52, fill)
    pill(s, 5.1, y + 0.2, tag, DEEP if fill == CREAM_L else WHITE, color=WHITE if fill == CREAM_L else fill)
    text(s, 6.75, y + 0.18, 5.8, 0.4, head, size=15, color=col, font=HEAD, bold=True)
    text(s, 6.75, y + 0.58, 5.8, 0.9, body, size=11.5, color=col)
source(s, "Hari tayang = stories yang berjarak kurang dari 6 jam. Metode statistik ada di catatan pembicara. Sumber: unduhan data Instagram 24 Nov 2026.")
notes(s, "Stories adalah data terbesar untuk uji visual, yaitu 897 stories dalam 271 hari tayang. "
         "Metode: model binomial negatif per story dengan urutan, panjang hari tayang, video atau foto, dan bulan; galat dikelompokkan per hari tayang. Ciri tampilan tidak berbeda nyata (q 0,23 atau lebih). "
         "Setiap story diberi label secara otomatis: ada wajah atau tidak, berapa kata di layar, jenis tampilannya, dan apakah ada ajakan klik. "
         "Faktor yang paling menentukan ternyata urutan, karena story pertama mendapat 6,3 kunjungan profil per 1.000 tayangan, sedangkan story keempat dan seterusnya hanya 1,0. "
         "Balasan mengikuti pola yang sama, dengan 0,78 per 1.000 tayangan di story pertama dan 0,18 di story keempat dan seterusnya. "
         "Setelah urutan, jumlah story per hari, video atau foto, dan bulan disamakan, tidak ada satu pun fitur visual yang berbeda nyata setelah koreksi uji berganda. "
         "Untuk tim, artinya story pertama setiap hari perlu membawa isi terkuat, sedangkan desain story tidak perlu dipoles lama. "
         "Kolom balasan dalam data diambil dari isian Balasan. Isian Tanggapan bernilai 0 di semua story, jadi tidak dipakai. "
         "Total balasan hanya 62.")

# --- Appendix: machine vision method
s = slide()
title(s, "Metode machine vision: apa yang diukur dan seberapa tepat")
text(s, 0.6, 1.4, 5.9, 5.4, [[("Data dan alat", {"bold": True, "color": DEEP, "size": 18, "font": HEAD})],
                            "106 post feed dengan file media: 60 reel dan 46 gambar. Carousel tidak ikut karena unduhan Meta tidak mengaitkan slide dengan post",
                            "897 stories sejak 1 Juli 2025 dari unduhan data 24 Nov 2026",
                            "Semua berjalan di laptop: OpenCV untuk wajah dan potongan, Apple Vision untuk teks di layar, CLIP untuk jenis tampilan. Tidak ada gambar yang diunggah",
                            [("Lima fitur yang ditetapkan sebelum melihat hasil", {"bold": True, "color": DEEP, "size": 16, "font": HEAD})],
                            "Wajah di 0 sampai 2 detik, jenis tampilan, jumlah kata di layar, kecepatan reel (potongan dan detik pertama bicara), kalimat tanya atau kata perasaan di layar. Stories ditambah ajakan klik"], size=13, space=7)
text(s, 6.85, 1.4, 5.9, 5.4, [[("Ketepatan label dan batasan", {"bold": True, "color": DEEP, "size": 18, "font": HEAD})],
                             "Wajah: sekitar 29 dari 30 benar pada sampel yang dicek manual, setelah pendeteksi diperketat",
                             "Jenis tampilan: sekitar 4 dari 5 benar. Dua kelas (promo psikolog, kartu di atas foto) ditambah setelah cek pertama",
                             "Subtitle reel dibuat otomatis oleh Instagram dan kadang tertulis dalam bahasa lain, jadi isi ucapan kurang bisa dipakai. Waktu ucapan tetap bisa dipakai",
                             "Feed hanya 88 post organik, jadi hasilnya indikasi. Uji ketat dipakai di stories",
                             "Kecerahan, saturasi, dan porsi warna brand hanya dicatat dan tidak diuji",
                             "Koreksi Benjamini-Hochberg dipakai di setiap blok uji"], size=13, space=7)
source(s, "Skrip: SocialMediaTracking/analysis/vision.py. Tabel fitur disimpan di raw/_confidential karena teks stories bisa memuat nama akun follower.")
notes(s, "Slide ini menjelaskan cara mesin membaca gambar, supaya tim tahu seberapa jauh hasilnya bisa dipercaya. "
         "Label wajah sudah cukup tepat. Akurasinya dicek pada sampel 30 gambar. Label jenis tampilan masih keliru sekitar satu dari lima, terutama antara poster acara dan promo psikolog. "
         "Carousel perlu menunggu indeks slide dari Meta atau penarikan data lewat API.")

# --- Appendix: machine vision results table
s = slide()
title(s, "Hasil uji per fitur visual: rasio dibanding pembanding",
      "Angka 1,00 berarti sama. ● = lolos koreksi uji berganda, ◐ = p < 0,10 tetapi belum lolos. Stories memakai kontrol urutan, feed memakai kontrol format, semester, dan kata perasaan di caption")
rows = [("Fitur visual", "Kunjungan profil", "Balasan", "Keluar", "Lanjut ke story berikut", "Follow", "Save"),
        ("Ada wajah (0 sampai 2 detik)", "1,11", "0,82", "0,94", "0,91", "1,64", "0,87"),
        ("Foto orang vs kartu teks", "1,51", "1,65", "0,99", "1,15", "1,65", "1,09"),
        ("Promo psikolog vs kartu teks", "1,13", "1,35", "0,98", "0,90", "2,35 ◐", "1,87"),
        ("Poster acara vs kartu teks", "0,98", "1,49", "1,36", "1,16", "0 follow dari 9", "0,08 ◐"),
        ("Jumlah kata di layar, per 2x", "0,94", "1,09", "1,01", "0,93 ◐", "0,97", "1,17"),
        ("Kalimat tanya atau perasaan di layar", "0,96", "1,32", "0,96", "1,04", "0,83", "0,88"),
        ("Ajakan klik di layar (stories)", "0,42 ◐", "0,50", "0,90", "0,87", "–", "–"),
        ("Bersuara setelah 3 detik (reel)", "–", "–", "–", "–", "0,31 ◐", "0,42 ◐"),
        ("Potongan per 10 detik (reel)", "–", "–", "–", "–", "0,95", "0,92")]
text(s, 3.55, 1.72, 6.2, 0.3, "STORIES (897)", size=11, color=BLUE_D, bold=True, align=PP_ALIGN.CENTER)
text(s, 9.8, 1.72, 2.9, 0.3, "FEED ORGANIK (88)", size=11, color=TERRA, bold=True, align=PP_ALIGN.CENTER)
tbl = s.shapes.add_table(len(rows), 7, Inches(0.6), Inches(2.05), Inches(12.1), Inches(4.6)).table
for j, wd in enumerate([2.95, 1.55, 1.45, 1.45, 1.75, 1.6, 1.35]): tbl.columns[j].width = Inches(wd)
for i, r in enumerate(rows):
    for j, v in enumerate(r):
        cell = tbl.cell(i, j); cell.fill.solid()
        cell.fill.fore_color.rgb = rgb(DEEP if i == 0 else (CREAM_L if j >= 5 else (WHITE if i % 2 else "FBF3E4")))
        cell.margin_left = cell.margin_right = Inches(0.08); cell.margin_top = cell.margin_bottom = Inches(0.03)
        tf = cell.text_frame; tf.word_wrap = True; tf.paragraphs[0].alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
        run = tf.paragraphs[0].add_run(); run.text = v; f = run.font; f.name = BODY; f.size = Pt(11.5 if i else 11)
        f.bold = i == 0 or "◐" in v or "0 follow" in v; f.color.rgb = rgb(WHITE if i == 0 else INK)
source(s, "Rasio dari regresi binomial negatif. Tidak ada fitur yang lolos koreksi Benjamini-Hochberg (q terendah: stories 0,23, save poster 0,085). Poster: 0 follow sehingga rasionya tidak bisa diestimasi.")
notes(s, "Tabel ini berisi semua uji yang dijalankan, termasuk yang hasilnya tidak berbeda, supaya tidak ada temuan yang dipilih-pilih. "
         "Di stories tidak ada fitur visual yang lolos koreksi. Ajakan klik di layar justru cenderung menurunkan kunjungan profil, tetapi belum lolos koreksi. "
         "Di feed, dua sinyal yang paling konsisten adalah poster acara yang tidak membawa follow maupun save, dan reel yang terlambat bersuara.")

# --- Appendix: teardown of organic reels (vision.teardown -> deck/charts/v_td_*.png and v_teardown.csv)
import csv
TD = list(csv.DictReader(open(CHARTS / "v_teardown.csv")))
s = slide()
title(s, "Teardown reel: 10 reel organik teratas dan 10 terbawah",
      "Diurutkan berdasarkan follow per 1.000 jangkauan (rata-rata 6,2), hanya reel organik dengan jangkauan minimal 300. Contoh dipilih dari angka, bukan dari selera")
for tag, lab, fill, col, y in [("top", "TERATAS", BLUE, BLUE_D, 1.65), ("bottom", "TERBAWAH", TERRA, MID, 4.28)]:
    pill(s, 0.6, y, lab, fill, w=1.25)
    for r in [r for r in TD if r["tag"] == tag]:
        x = 0.6 + (int(r["i"]) - 1) * 1.21
        img(s, f"v_td_{tag}_{r['i']}", x, y + 0.3, 1.04, 1.85)
        fr = f"{float(r['fr']):.1f}".replace(".", ",")
        text(s, x, y + 2.17, 1.15, 0.45, [[(fr, {"bold": True, "color": col, "size": 10})], f"{r['date']}, {r['speech']}"],
             size=8, color=MUTED, space=0)
source(s, "Sebagian besar reel terbawah tayang pada 2025, saat jangkauan akun lebih rendah. Model di slide hasil uji sudah menyamakan semester, contoh ini belum. Sumber: vision.py (teardown).")
notes(s, "Lembar ini dipakai tim konten untuk membandingkan langsung tampilan reel terbaik dan terburuk di akun kita. "
         "Angka tebal adalah follow per 1.000 jangkauan. Baris kecil di bawahnya menunjukkan bulan tayang dan detik pertama orang bicara menurut subtitle. "
         "Sembilan dari sepuluh reel teratas menampilkan orang yang bicara ke kamera sejak detik pertama.")


# --- Appendix: DM funnel per product and cost per chat (dm_funnel.py)
s = slide()
title(s, "DM calon klien per produk: dari pesan masuk sampai order",
      "279 calon klien DM 2026. Career Reading 2026 menyumbang 113 percakapan, dan hampir semuanya langsung menerima link pendaftaran")
rows = [("Produk yang ditanyakan", "DM", "Dibalas", "Harga atau info", "Dapat link", "Membalas setelah link", "Cocok dengan order"),
        ("Career Reading 2026 (event)", "113", "113", "107", "112", "38", "2"),
        ("Career Compass dan asesmen", "53", "53", "40", "42", "11", "1"),
        ("Konseling", "31", "28", "14", "10", "6", "0"),
        ("Career Reading 1-on-1", "19", "19", "13", "14", "7", "2"),
        ("CareerMaxxing", "9", "9", "4", "9", "4", "0"),
        ("Wellness Check-in", "9", "9", "6", "3", "2", "0"),
        ("Paket Berjeda", "7", "7", "5", "0", "0", "0"),
        ("Belum jelas", "38", "34", "5", "4", "1", "0"),
        ("Total", "279", "272", "194", "194", "69", "5")]
tbl = s.shapes.add_table(len(rows), 7, Inches(0.6), Inches(1.85), Inches(8.3), Inches(4.4)).table
for j, wd in enumerate([2.6, 0.7, 0.85, 1.0, 0.95, 1.15, 1.05]): tbl.columns[j].width = Inches(wd)
for i, r in enumerate(rows):
    for j, v in enumerate(r):
        cell = tbl.cell(i, j); cell.fill.solid()
        cell.fill.fore_color.rgb = rgb(DEEP if i == 0 else (CREAM_L if i == len(rows) - 1 else (WHITE if i % 2 else "FBF3E4")))
        cell.margin_left = cell.margin_right = Inches(0.07); cell.margin_top = cell.margin_bottom = Inches(0.03)
        tf = cell.text_frame; tf.word_wrap = True; tf.paragraphs[0].alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
        run = tf.paragraphs[0].add_run(); run.text = v; f = run.font; f.name = BODY; f.size = Pt(11.5 if i else 10.5)
        f.bold = i in (0, len(rows) - 1); f.color.rgb = rgb(WHITE if i == 0 else INK)
text(s, 9.2, 1.85, 3.55, 4.6, [[("Semua DM pertama 2026: 775", {"bold": True, "color": DEEP, "size": 15, "font": HEAD})],
                              "Pelamar volunteer dan psikolog: 322",
                              "Calon klien: 279",
                              "Kirim post atau reaksi saja: 83",
                              "Kerja sama dan B2B: 53",
                              "Lainnya: 38",
                              [("Asal calon klien", {"bold": True, "color": DEEP, "size": 15, "font": HEAD})],
                              "Iklan click-to-message: 238 (85%)",
                              "Mengetik langsung: 26",
                              "Membagikan post atau reel: 12",
                              "Membalas story: 3"], size=12.5, space=5)
source(s, "Cocok dengan order = nama di DM sama dengan pembeli Coreitera atau klien konseling (minimal dua kata), 0 sampai 8 hari setelah DM. Rekap order sampai Juni 2026, jadi ini batas bawah. Pembelian tiket loket tidak tercatat.")
notes(s, "Tabel ini merinci tahap per produk. Career Reading 2026 paling banyak ditanyakan karena iklan click-to-message di Januari dan Februari mengarah ke event itu. "
         "Hampir semua penanya Career Reading langsung menerima link loket, dan 38 dari 112 membalas lagi. Pembelian tiketnya tidak ada di data kita. "
         "Konseling hanya 31 percakapan, dan baru 10 yang diarahkan ke WhatsApp atau link. Sisanya berhenti setelah info harga. "
         "Kelompok tujuan dibuat otomatis dari kata di percakapan tiga hari pertama. Pada cek sampel, salah label terbesar terjadi antara pelamar dan calon klien yang menerima pesan rekrutmen.")

s = slide()
title(s, "Biaya per chat berubah bila DM ikut dihitung",
      "Rekap leads hanya mencatat 18 chat di Q1, padahal ada 152 calon klien lewat DM. Q1 tidak lagi delapan kali lebih mahal dari Q4, tetapi sekitar 1,2 sampai 1,5 kali")
rows = [("Kuartal 2026", "Belanja iklan", "Chat IG di rekap", "Calon klien DM", "Gabungan", "Rp per chat (rekap)", "Rp per chat (gabungan)"),
        ("Q1", "Rp5,15 jt", "18", "152", "152", "Rp286 rb", "Rp34 rb"),
        ("Q2", "Rp1,59 jt", "7", "35", "35 sampai 36", "Rp227 rb", "Rp44 sampai 45 rb"),
        ("Q3", "Rp2,25 jt", "35", "72", "81 sampai 90", "Rp64 rb", "Rp25 sampai 28 rb"),
        ("Q4 (Okt sampai 20 Nov)", "Rp1,47 jt", "51", "20", "51 sampai 64", "Rp29 rb", "Rp23 sampai 29 rb")]
tbl = s.shapes.add_table(len(rows), 7, Inches(0.6), Inches(1.85), Inches(12.1), Inches(2.3)).table
for j, wd in enumerate([2.3, 1.45, 1.45, 1.45, 1.6, 1.75, 2.1]): tbl.columns[j].width = Inches(wd)
for i, r in enumerate(rows):
    for j, v in enumerate(r):
        cell = tbl.cell(i, j); cell.fill.solid()
        cell.fill.fore_color.rgb = rgb(DEEP if i == 0 else (CREAM_L if j == 6 else (WHITE if i % 2 else "FBF3E4")))
        cell.margin_left = cell.margin_right = Inches(0.08); cell.margin_top = cell.margin_bottom = Inches(0.03)
        tf = cell.text_frame; tf.word_wrap = True; tf.paragraphs[0].alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
        run = tf.paragraphs[0].add_run(); run.text = v; f = run.font; f.name = BODY; f.size = Pt(12 if i else 11)
        f.bold = i == 0 or j == 6; f.color.rgb = rgb(WHITE if i == 0 else INK)
text(s, 0.6, 4.45, 5.9, 2.4, [[("Cara membaca", {"bold": True, "color": DEEP, "size": 15, "font": HEAD})],
     "Gabungan memakai rentang. Angka kecil menganggap semua chat di rekap juga pernah masuk DM, angka besar menganggap hanya yang diarahkan dari DM yang mungkin tercatat dua kali.",
     "Q1 tetap kuartal dengan belanja terbesar, tetapi biaya per chatnya dekat dengan Q3 dan Q4."], size=12.5, space=6)
text(s, 6.85, 4.45, 5.9, 2.4, [[("Model chat harian dengan DM, iklan disamakan", {"bold": True, "color": DEEP, "size": 15, "font": HEAD})],
     "Post yang menjual atau mengajak booking diikuti DM calon klien 3,2x (q < 0,001). Kata ‘sesi’ 3,0x, kata layanan 2,5x, dan ajakan bercerita 2,2x (q 0,04).",
     "Sebagian besar DM ini datang dari iklan post yang sama, jadi angkanya mengukur post yang diiklankan, bukan konten organik."], size=12.5, space=6)
source(s, "Belanja = tagihan Meta Ads tanpa top-up. Chat IG di rekap = rekap leads sumber Instagram. Model: binomial negatif harian 1 Jan sampai 20 Nov 2026, koreksi Benjamini-Hochberg. Skrip: dm_funnel.py, chat_model.py.")
notes(s, "Slide ini menunjukkan asal angka biaya per chat di bagian kuartal. Versi deck sebelumnya menulis biaya per chat Q1 Rp286 ribu karena rekap leads Januari sampai Maret hanya berisi 18 chat Instagram, sedangkan unduhan pesan menunjukkan 152 calon klien. "
         "Setelah DM ikut dihitung, biaya per chat Q1 sekitar Rp34 ribu. Angka ini masih di atas Q3 dan Q4, tetapi selisihnya jauh lebih kecil. "
         "Kualitas chat tiap kuartal tetap bisa berbeda. Di Q1 sebagian besar DM menanyakan event Career Reading, sedangkan di Q3 dan Q4 chat datang dari iklan wajah psikolog yang mengarah ke konseling. "
         "Untuk keputusan anggaran, ukuran yang tepat tetap order dan sesi berbayar per rupiah, dan itu perlu kode kampanye di setiap link.")

# --- Appendix: forecast method (forecast_2027.py)
s = slide()
title(s, "Metode proyeksi: model berhierarki, bukan forecast machine learning",
      "Statistik dan simulasi berjalan di Python (forecast_2027.py). Excel TJ_Proyeksi_2027.xlsx hanya lapisan asumsi dan skenario yang bisa diubah tim")
text(s, 0.6, 1.8, 5.9, 5.0, [[("Struktur model", {"bold": True, "color": DEEP, "size": 18, "font": HEAD})],
     "Anggaran → post per format → jangkauan → follow per 1.000 → follower bertahan",
     "Anggaran iklan chat → chat → formulir (dipisah iklan dan bukan iklan) → bayar",
     "Follow: binomial negatif, format dan semester efek tetap, topik efek acak (empirical Bayes)",
     "Konversi: distribusi beta dari data Agu sampai Nov 2026 (131 chat, 22 formulir, 10 klien berbayar)",
     "Monte Carlo 5.000 putaran, hasil P10, P50, dan P90 per bulan",
     f"Uji balik Jul sampai Okt 2026: model {FC['backtest']['model_kept_per_month']} follower per bulan, aktual {FC['backtest']['actual_kept_per_month']}. Model cenderung konservatif"], size=13, space=7)
text(s, 6.85, 1.8, 5.9, 5.0, [[("Kenapa bukan machine learning", {"bold": True, "color": DEEP, "size": 18, "font": HEAD})],
     "Datanya baru 11 bulan, dan alur chat baru tercatat rapi sejak Agustus. Model ML akan belajar dari sekitar 11 titik dan mudah overfit",
     "Gradient boosting di lampiran engagement tidak bisa menebak follow dari topik atau format",
     "Rencana 2027 mengubah inputnya (reels, anggaran, alur). Model yang hanya meneruskan pola lama tidak bisa menjawab 'bagaimana kalau'",
     [("Batasan", {"bold": True, "color": DEEP, "size": 18, "font": HEAD})],
     "Jangkauan per reel dianggap sama dengan S2 2026. Biaya per follow boost Rp6.000 masih estimasi. Kenaikan konversi Q1 adalah rencana, bukan data. Rencana masih per semester dan perlu dipecah per kuartal"], size=13, space=7)

# ---------------------------------------------------------------- Appendix
s = slide()
title(s, "Lampiran: data, metode, batasan")
text(s, 0.6, 1.5, 5.9, 5.3, [[("Data", {"bold": True, "color": DEEP, "size": 18, "font": HEAD})],
                            "260 post feed (Jul 2025 sampai 22 Nov 2026), ekspor Meta Business Suite",
                            "Unduhan data Instagram 24 Nov 2026: jangkauan organik gambar, 724 stories, follower per bulan bergabung",
                            "Tagihan Meta Ads: Rp10,45 juta (2026)",
                            "Rekap leads: 180 chat 2026, 65 dengan label kampanye",
                            "Unduhan pesan Instagram 25 Nov 2026: 775 DM pertama 2026, 279 calon klien (dm_funnel.py)",
                            "Sampel rekap order Coreitera: 36 order Career Compass dari TJ (Jan sampai 17 Jun 2026), tanpa Telering dan BI"], size=14, space=8)
text(s, 6.85, 1.5, 5.9, 5.3, [[("Metode dan batasan", {"bold": True, "color": DEEP, "size": 18, "font": HEAD})],
                             "Follow: regresi binomial negatif (follow ~ jangkauan + format + topik + tugas + boost)",
                             "Chat: DM calon klien + rekap leads tanpa data ganda, 3 hari setelah post dibanding rata-rata bulan itu; uji permutasi. Versi kedua menyamakan belanja iklan harian (chat_model.py)",
                             "Kata kunci: uji permutasi per kata/kelompok kata, dengan koreksi Benjamini-Hochberg untuk uji berganda",
                             "Penanda boost pasti hanya untuk gambar; reels/carousel memakai jangkauan ≥ 5.000",
                             "Topik < 10 post (anak, B2B, rekrutmen) perlu data lagi",
                             "Chat belum terhubung ke pembayaran, jadi ROAS chat belum bisa dihitung",
                             "Engagement: rate per 1.000 jangkauan organik, GLM per ukuran dan gradient boosting dengan uji silang"], size=14, space=8)
source(s, "Skrip: SocialMediaTracking/analysis/content.py, build_deck.py. Lembar ‘Content’ di TJ_Growth_View_2026.xlsx.")


# ---------------------------------------------------------------- Reorder: main deck (max 27 with the appendix divider) then appendix
appx_div = divider("A", "Lampiran", "Analisis pendukung: model, kata kunci, engagement, iklan chat, event, kontributor, boost, B2B, machine vision, dan DM")
MAIN = ["TEMAN JOURNEY", "Fokus 2027", "Kebocoran 2026", "DM 2026 memuat 279", "Views organik naik 4x", "Di S2 2026 iklan dipangkas",
        "Q1 dan Q2 2026 menyerap", "Anggaran 2027: Q1", "Reels membawa 3,2x", "Seperempat post 2026",
        "Burnout membawa follow", "Bingung jurusan membawa follow", "Save sejalan dengan follow",
        "Kalimat pertama menentukan", "Buka caption dengan isi", "Reel yang berhasil", "Follow dan chat butuh resep berbeda", "Karier belum digarap Ibunda", "Topik anak dari sisi anak", "Satu minggu konten 2027",
        "Story pertama setiap hari", "Isi brief sebelum produksi", "Career Reading lemah untuk follow", "Hampir 500 pengguna", "Follower organik tanpa",
        "Feed untuk follower", "Boost hanya reel yang", "Bila gerbang Q1 lolos", "Q1 menutup kebocoran", "Porsi per bulan", "Porsi topik 2027", "Target 2027"]
def first_text(sl):
    return next((sh.text_frame.text for sh in sl.shapes if sh.has_text_frame and sh.text_frame.text.strip()), "")
lst = prs.slides._sldIdLst; ids = list(lst); slides = list(prs.slides)
info = [(sid, sl, first_text(sl)) for sid, sl in zip(ids, slides)]
main = [next(x for x in info if x[2].startswith(k)) for k in MAIN]
div_ = next(x for x in info if x[1] is appx_div)
drop = [x for x in info if x[2] in ("01", "02", "03", "04", "05", "06", "07")]
rest = [x for x in info if x not in main and x is not div_ and x not in drop]
for sid, sl, t in drop: prs.part.drop_rel(sid.rId); lst.remove(sid)
for sid, sl, t in main + [div_] + rest: lst.remove(sid); lst.append(sid)
for k, (sid, sl, t) in enumerate(rest, 1):
    pill(sl, 11.75, 0.12, f"LAMPIRAN {k}", CREAM_D, INK, w=1.2)
assert len(main) + 1 <= 34   # 25 + two machine-vision slides + one DM slide (25 Nov 2026) + parent/counseling topics (26 Nov 2026)

OUT.parent.mkdir(exist_ok=True); prs.save(OUT); print(OUT, len(prs.slides), "slides")
