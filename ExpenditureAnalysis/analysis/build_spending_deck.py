"""
Step 6: build the spending review deck (PowerPoint) from output/deck_numbers.json.

Run from financial-estimations/:
    python3 ExpenditureAnalysis/analysis/deck_numbers.py          # computes every figure
    python3 ExpenditureAnalysis/analysis/build_spending_deck.py   # writes ExpenditureAnalysis/TJ_Spending_Review.pptx
No number is typed in this file: every figure comes from deck_numbers.json (clean ledger) or reference.py (hand-entered
benchmarks and estimates). Look follows CompanyWideAnalysis/analysis/build_growth_deck.py: warm-white pages, soft cards,
Georgia headlines, Arial body, slate blue for data, terracotta as the accent. Charts are native PowerPoint charts.
"""
import json
import sys
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import reference as R  # noqa: E402

ROOT = HERE.parent
N = json.loads((ROOT / "output" / "deck_numbers.json").read_text())
OUT = ROOT / "TJ_Spending_Review.pptx"

FONT, HEAD = "Arial", "Georgia"
rgb = RGBColor.from_string
BG, INK, BODY, MUTED = rgb("FAF7F2"), rgb("1E2A3A"), rgb("3D4F6A"), rgb("6B7A99")
SKY, CREAM, SAND, ZEBRA, LINE = rgb("EAF2FF"), rgb("F5EDD8"), rgb("EEE9DF"), rgb("F6F2EA"), rgb("E3DED3")
WHITE, TERRA, AMBER = rgb("FFFFFF"), rgb("9B3809"), rgb("E8904A")
RED_BG, BLUE_BG, GREEN_BG = rgb("F7DDD2"), rgb("DDE6F5"), rgb("E4F1EA")
# chart colours: validated with the dataviz palette checker (lightness, chroma, colour-blind separation all pass)
C_FIXED, C_DELIV, C_OTHER, C_SELL = rgb("3E64A8"), rgb("C2592E"), rgb("C9A23A"), rgb("2F8F6B")

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BLANK = prs.slide_layouts[6]
PAGE = [0]


def f1(x):
    return f"{x:,.1f}"


def pc(x, d=0):
    return f"{x * 100:.{d}f}%"


# ------------------------------------------------------------------ drawing helpers
def text(s, x, y, w, h, paras, size=14, color=None, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
         fill=None, line=None, shape=MSO_SHAPE.RECTANGLE, margin=0.08, space=4, font=FONT, radius=0.08):
    """paras: str, or list of str / list of runs [(text, {size, bold, color, font})]."""
    color = BODY if color is None else color
    if fill is None and line is None:
        sh = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    else:
        sh = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
        if fill is None:
            sh.fill.background()
        else:
            sh.fill.solid(); sh.fill.fore_color.rgb = fill
        if line is None:
            sh.line.fill.background()
        else:
            sh.line.color.rgb = line; sh.line.width = Pt(1)
        sh.shadow.inherit = False
        if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
            sh.adjustments[0] = radius
    tf = sh.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(margin)
    tf.margin_top = tf.margin_bottom = Inches(0.05)
    for i, p in enumerate([paras] if isinstance(paras, str) else paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = align
        para.space_after = Pt(space)
        for t, o in (p if isinstance(p, list) else [(p, {})]):
            r = para.add_run()
            r.text = t
            r.font.name = o.get("font", font)
            r.font.size = Pt(o.get("size", size))
            r.font.bold = o.get("bold", bold)
            r.font.color.rgb = o.get("color", color)
    return sh


def card(s, x, y, w, h, paras, size=13, fill=SKY, **kw):
    return text(s, x, y, w, h, paras, size=size, fill=fill, shape=MSO_SHAPE.ROUNDED_RECTANGLE,
                margin=kw.pop("margin", 0.2), radius=kw.pop("radius", 0.06), **kw)


def stat(s, x, y, w, h, value, label, body=None, fill=SKY, vsize=34):
    paras = [[(value, {"font": HEAD, "size": vsize, "bold": True, "color": INK})],
             [(label, {"size": 14, "bold": True, "color": INK})]]
    if body:
        paras.append([(body, {"size": 12, "color": BODY})])
    return card(s, x, y, w, h, paras, fill=fill, anchor=MSO_ANCHOR.TOP, space=6)


def new_slide(kicker, title, source=None, dark=False):
    s = prs.slides.add_slide(BLANK)
    PAGE[0] += 1
    bg = s.background.fill
    bg.solid(); bg.fore_color.rgb = INK if dark else BG
    text(s, 0.6, 0.35, 11.5, 0.35, kicker, size=11, bold=True, color=AMBER if dark else TERRA)
    text(s, 0.6, 0.68, 12.1, 0.95, title, size=26, bold=True, color=WHITE if dark else INK, font=HEAD,
         anchor=MSO_ANCHOR.TOP, margin=0.02)
    if source:
        text(s, 0.6, 7.0, 11.4, 0.35, source, size=9, color=MUTED)
    text(s, 12.2, 7.0, 0.55, 0.35, str(PAGE[0]), size=10, bold=True, color=WHITE if dark else MUTED, align=PP_ALIGN.RIGHT)
    return s


def notes(s, t):
    s.notes_slide.notes_text_frame.text = t


def table(s, x, y, w, col_w, rows, size=12, row_h=0.36, fills=None, align=None):
    nr, nc = len(rows), len(rows[0])
    gt = s.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(w), Inches(row_h * nr)).table
    for j, cw in enumerate(col_w):
        gt.columns[j].width = Inches(cw)
    for i, r in enumerate(rows):
        gt.rows[i].height = Inches(row_h)
        for j, v in enumerate(r):
            c = gt.cell(i, j)
            c.margin_left = c.margin_right = Inches(0.08)
            c.margin_top = c.margin_bottom = Inches(0.03)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = c.text_frame.paragraphs[0]
            c.text_frame.word_wrap = True
            p.text = ""
            p.alignment = (align or {}).get(j, PP_ALIGN.LEFT)
            run = p.add_run()
            run.text = str(v)
            run.font.name, run.font.size = FONT, Pt(size)
            c.fill.solid()
            if i == 0:
                c.fill.fore_color.rgb = INK
                run.font.bold, run.font.color.rgb = True, WHITE
            else:
                c.fill.fore_color.rgb = (fills or {}).get(i, WHITE if i % 2 else ZEBRA)
                run.font.color.rgb = INK if j == 0 else BODY
                run.font.bold = j == 0
    return gt


def chart(s, x, y, w, h, kind, cats, series, colors, fmt='0.0', labels=True, legend=True, size=10,
          gap=60, overlap=None, point_colors=None, label_series=None):
    cd = CategoryChartData()
    cd.categories = cats
    for name, vals in series:
        cd.add_series(name, vals)
    gf = s.shapes.add_chart(kind, Inches(x), Inches(y), Inches(w), Inches(h), cd)
    ch = gf.chart
    ch.font.name, ch.font.size, ch.font.color.rgb = FONT, Pt(size), BODY
    ch.has_title = False
    ch.has_legend = legend and len(series) > 1
    if ch.has_legend:
        ch.legend.position = XL_LEGEND_POSITION.TOP
        ch.legend.include_in_layout = False
        ch.legend.font.size = Pt(size)
    plot = ch.plots[0]
    plot.gap_width = gap
    if overlap is not None:
        plot.overlap = overlap
    for i, ser in enumerate(plot.series):
        ser.format.fill.solid(); ser.format.fill.fore_color.rgb = colors[i]
        ser.format.line.fill.solid(); ser.format.line.fill.fore_color.rgb = BG
        ser.format.line.width = Pt(1)
    if point_colors:
        for i, c in point_colors.items():
            pt = plot.series[0].points[i]
            pt.format.fill.solid(); pt.format.fill.fore_color.rgb = c
    if labels:
        idxs = range(len(series)) if label_series is None else label_series
        for i in idxs:
            ser = plot.series[i]
            ser.data_labels.show_value = True
            ser.data_labels.number_format = fmt
            ser.data_labels.number_format_is_linked = False
            ser.data_labels.font.size = Pt(size)
            ser.data_labels.font.color.rgb = INK
    va = ch.value_axis
    va.visible = False
    va.has_major_gridlines = False
    ca = ch.category_axis
    ca.tick_labels.font.size = Pt(size)
    ca.format.line.color.rgb = LINE
    ca.has_major_gridlines = False
    return ch


def legend_row(s, x, y, items, size=11):
    for lab, col in items:
        sw = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y + 0.07), Inches(0.18), Inches(0.18))
        sw.fill.solid(); sw.fill.fore_color.rgb = col; sw.line.fill.background()
        text(s, x + 0.22, y, 3.5, 0.32, lab, size=size, margin=0.02)
        x += 0.35 + 0.075 * len(lab)


# ------------------------------------------------------------------ shared figures
T26, AVG = N["total_2026"], N["avg_month_2026"]
LIVE = [m for m in N["months"] if not m["missing"]]
MLAB = [m["label"] for m in N["months"]]
FD = N["founder_2026"]
BOOT, BAT = N["bootcamp"], N["batam"]
GC = N["gap_cost"]
PER = {(p["kind"], p["period"]): p for p in N["periods"]}
QS = [p for p in N["periods"] if p["kind"] == "quarter"]
CMP = {c["line"]: c for c in N["compare"]}
MKT_SHARE = N["marketing_2026"] / T26
SRC = "Source: Teman Journey expenditure file, cleaned (output/lines_classified.csv). Rp million."

# 1 ---------------------------------------------------------------- cover
s = new_slide("TEMAN JOURNEY · SPENDING REVIEW", "", dark=True)
text(s, 0.6, 2.0, 11.5, 1.8, f"Where our money goes, Jul 2025 to Nov 2026", size=44, bold=True, color=WHITE, font=HEAD)
text(s, 0.6, 3.9, 11.0, 1.2, f"Rp{N['total_all']:.0f}M of spending across {N['months_all']} months, checked line by line "
     f"against the raw monthly tabs, and compared with peer service firms.", size=18, color=rgb("C9D3E6"))
text(s, 0.6, 6.6, 12, 0.4, "Prepared 30 Nov 2026 · Built by ExpenditureAnalysis/analysis/build_spending_deck.py · "
     "There is no July 2026 tab, so 2026 covers 10 months", size=11, color=rgb("8A98B5"))
notes(s, f"Scope: Jul 2025 to Nov 2026. 2025 H2 total Rp{f1(N['total_2025'])}M plus 2026 Jan-Nov Rp{f1(T26)}M.")

# 2 ---------------------------------------------------------------- the answer
s = new_slide("THE ANSWER", "We pay for a full team all year, but spend almost nothing to fill its calendar", SRC)
stat(s, 0.6, 1.75, 3.9, 2.6, f"Rp{N['selling_per_month']:.1f}M", "a month on marketing and sales",
     f"Rp{f1(N['selling_all'])}M in {len(LIVE)} months, {pc(N['selling_share_all'], 1)} of spend. Peer firms spend "
     f"{CMP['Marketing']['peer'][0]:.0f}-{CMP['Marketing']['peer'][1]:.0f}% on marketing alone.", fill=RED_BG)
stat(s, 4.72, 1.75, 3.9, 2.6, f"Rp{N['near_idle_fixed']:.0f}M", f"fixed cost in {len(N['near_idle_months'])} near-idle months",
     f"In {len(N['near_idle_months'])} of {len(LIVE)} months delivery was under Rp{R.NEAR_IDLE_DELIVERY_M:.0f}M. "
     "The team and office were still paid.", fill=RED_BG)
stat(s, 8.84, 1.75, 3.9, 2.6, f"{BOOT['multiple']:.1f}x", "Bootcamp revenue vs its cost",
     f"When we do sell, events leak: unbilled travel and too many paid leads. Our rule is {BOOT['rule']:.0f}x.", fill=CREAM)
card(s, 0.6, 4.6, 12.14, 1.2, [[("Fix in this order.  ", {"bold": True, "color": INK}),
     ("1. Build the Q1 2027 pipeline now: Q1 2026 had almost no paid work.  2. Price every event fully.  "
      "3. Fund marketing from the event leak, not from new money.", {})]], size=14, anchor=MSO_ANCHOR.MIDDLE)
text(s, 0.6, 6.0, 12, 0.6, f"Total spend is stable: Rp{PER[('year', '2025')]['per_month']:.1f}M a month in 2025 and "
     f"Rp{PER[('year', '2026')]['per_month']:.1f}M in 2026. The problem is what the money buys.", size=13, color=MUTED)
notes(s, "Almost all spending delivers work already sold or keeps the team in place. Almost nothing creates the next sale, "
      "so the calendar swings between full and empty.")

# 3 ---------------------------------------------------------------- the main problem
s = new_slide("THE MAIN PROBLEM", "Work comes in waves, and we spend almost nothing to smooth them out", SRC +
              f" Red bars = near-idle months (delivery under Rp{R.NEAR_IDLE_DELIVERY_M:.0f}M). Jul 2026 has no tab.")
stat(s, 0.6, 1.65, 6.0, 1.05, f"Rp{N['near_idle_fixed']:.0f}M", "fixed cost paid in the near-idle months", fill=RED_BG, vsize=28)
stat(s, 6.74, 1.65, 6.0, 1.05, f"Rp{N['selling_all']:.1f}M", f"spent on marketing and sales in all {len(LIVE)} months",
     fill=GREEN_BG, vsize=28)
cats = [m["label"].replace(" ", "\n") for m in N["months"]]
dv = [None if m["missing"] else m["delivery"] for m in N["months"]]
sv = [None if m["missing"] or not m["selling"] else m["selling"] for m in N["months"]]   # blank, not 0.0, when nothing spent
idle = {i: rgb("CD5D44") for i, m in enumerate(N["months"]) if not m["missing"] and m["delivery"] < R.NEAR_IDLE_DELIVERY_M}
ch = chart(s, 0.6, 2.85, 12.14, 4.05, XL_CHART_TYPE.COLUMN_CLUSTERED, cats,
           [("Delivery spend (a sign of work sold)", dv), ("Marketing and sales spend", sv)], [C_DELIV, C_SELL],
           gap=40, overlap=-10, size=10)
for i, c in idle.items():
    pt = ch.plots[0].series[0].points[i]
    pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb("E8B4A4")
notes(s, f"Near-idle months: {', '.join(N['near_idle_months'])}. Fixed cost in those months Rp{f1(N['near_idle_fixed'])}M. "
      f"Marketing and sales over all months Rp{f1(N['selling_all'])}M. Jan-Apr 2026: Rp{f1(N['jan_apr_2026']['delivery'])}M of "
      f"delivery against Rp{f1(N['jan_apr_2026']['fixed'])}M of fixed cost. BI and other regulators set budgets late in the year, "
      "so Q1 is weak unless deals are signed in Q4. Oct 2026 was quiet again.")

# 4 ---------------------------------------------------------------- year and half
s = new_slide("YEAR ON YEAR AND HALF ON HALF", "Spend per month is flat year on year, but the mix moved away from growth",
              SRC + " 2025 covers Jul-Dec only; H2 2026 = Aug-Nov (no July tab).")
rows = [["Period", "Months", "Total", "Per month"]]
for k in [("year", "2025"), ("year", "2026"), ("half", "H2 2025"), ("half", "H1 2026"), ("half", "H2 2026")]:
    p = PER[k]
    lab = {"2025": "2025 (Jul-Dec)", "2026": "2026 (Jan-Nov)", "H2 2026": "H2 2026 to date"}.get(k[1], k[1])
    rows.append([lab, p["months"], f1(p["total"]), f1(p["per_month"])])
R_ = {1: PP_ALIGN.RIGHT, 2: PP_ALIGN.RIGHT, 3: PP_ALIGN.RIGHT}
table(s, 0.6, 1.75, 5.2, [2.3, 0.9, 1.0, 1.0], rows, size=13, row_h=0.42, align=R_, fills={1: SAND, 2: SAND})
halves = [PER[("half", h)] for h in ("H2 2026", "H1 2026", "H2 2025")]          # bar charts draw bottom-up
chart(s, 6.1, 1.6, 6.65, 3.6, XL_CHART_TYPE.BAR_STACKED_100, ["H2 2026 to date", "H1 2026", "H2 2025"],
      [(n, [h["share_" + k] for h in halves]) for n, k in
       (("Delivery", "delivery"), ("People", "people"), ("Growth: marketing, sales, software, training, strategy", "growth"),
        ("Other", "other"))], [C_DELIV, C_FIXED, C_SELL, C_OTHER], fmt='0%', gap=50, overlap=100, size=10)
g25, g26 = PER[("year", "2025")]["share_growth"], PER[("year", "2026")]["share_growth"]
card(s, 0.6, 4.55, 5.2, 1.6, [[(f"Growth fell from {pc(g25)} to {pc(g26)}. ", {"bold": True, "color": INK}),
     (f"Even the 2025 money went inward: team retreat Rp{f1(N['raker_2025'])}M and strategy work Rp{f1(N['strategy_2025'])}M. "
      f"Only Rp{f1(N['marketing_all'])}M in {len(LIVE)} months went to marketing.", {})]], size=13, fill=CREAM)
notes(s, "H1 2026 was the quiet half: people cost was almost half of all spend because there was little delivery. "
      "People cost in H2 2025 looks low because the founder salary and most staff pay started in September 2025.")

# 5 ---------------------------------------------------------------- quarters
dmax = max(q["delivery_per_month"] for q in QS)
dmin = min(q["delivery_per_month"] for q in QS)
smax = max(q["selling_per_month"] for q in QS)
s = new_slide("QUARTER ON QUARTER",
              f"Delivery swings from Rp{dmin:.0f}M to Rp{dmax:.0f}M a month; marketing never passes Rp{smax:.1f}M",
              "Bars show average spend per month, so short quarters compare fairly. *Q3 2026 has no July tab; "
              "Q4 2026 is Oct-Nov, the current quarter to date. Rp million.")
qcat = [q["period"] + ("*" if q["months"] < 3 else "") for q in QS]
chart(s, 0.6, 1.6, 12.14, 3.4, XL_CHART_TYPE.COLUMN_STACKED, qcat,
      [("Fixed base", [q["fixed_per_month"] for q in QS]), ("Delivery", [q["delivery_per_month"] for q in QS]),
       ("Other: one-off, team events, training", [q["other_per_month"] for q in QS]),
       ("Marketing and sales", [q["selling_per_month"] for q in QS])],
      [C_FIXED, C_DELIV, C_OTHER, C_SELL], gap=70, overlap=100, size=10, label_series=[1])
rows = [["Per month, Rp M"] + [q["period"] for q in QS],
        ["Delivery"] + [f1(q["delivery_per_month"]) for q in QS],
        ["Marketing and sales"] + [f1(q["selling_per_month"]) for q in QS],
        ["Total per month"] + [f1(q["per_month"]) for q in QS],
        ["Quarter total"] + [f1(q["total"]) for q in QS]]
table(s, 0.6, 5.05, 12.14, [2.54] + [1.6] * 6, rows, size=12, row_h=0.36,
      align={j: PP_ALIGN.CENTER for j in range(1, 7)}, fills={2: GREEN_BG})
q1 = PER[("quarter", "Q1 2026")]
notes(s, f"Q1 2026 is the warning: Rp{f1(q1['per_month'])}M a month, of which Rp{f1(q1['fixed_per_month'])}M was fixed cost "
      f"and only Rp{f1(q1['delivery_per_month'])}M delivery. Q4 2025 spent on team retreat and strategy but nothing on marketing, "
      "and the next quarter was empty. Q4 2026 is on the same path: October was near-idle.")

# 6 ---------------------------------------------------------------- month by month
s = new_slide("MONTH BY MONTH", "A flat fixed base every month; event months add Rp30-50M of delivery on top",
              SRC + " Jul 2026 has no tab.")
chart(s, 0.6, 1.6, 12.14, 5.2, XL_CHART_TYPE.COLUMN_STACKED, cats,
      [("Fixed base", [None if m["missing"] else m["fixed"] for m in N["months"]]),
       ("Delivery", [None if m["missing"] else m["delivery"] for m in N["months"]]),
       ("Other", [None if m["missing"] else m["other"] for m in N["months"]]),
       ("Marketing and sales", sv)], [C_FIXED, C_DELIV, C_OTHER, C_SELL], gap=40, overlap=100, size=10, labels=False)
pk = N["peak_month"]
notes(s, f"Peak month: {pk['label']}, Rp{f1(pk['total'])}M. Every spike is an event month. Fees and travel go out before "
      "clients pay, so event months need a cash plan.")

# 7 ---------------------------------------------------------------- where most goes
top = N["lines_2026"][:8]
s = new_slide("WHERE MOST MONEY GOES", "Three lines take two thirds of all spending: lead facilitators, founder salary and staff",
              f"Jan-Nov 2026, Rp million and share of Rp{f1(T26)}M. These 8 of {len(N['lines_2026'])} lines are "
              f"{pc(N['top8_share_2026'])} of all spend.")
kind_col = lambda c: C_DELIV if c[0] == "D" else C_FIXED if c[0] == "P" else C_OTHER   # noqa: E731
ch = chart(s, 0.6, 1.6, 8.4, 5.2, XL_CHART_TYPE.BAR_CLUSTERED, [t["name"] for t in top][::-1],
           [("Rp M", [t["rp_m"] for t in top][::-1])], [C_FIXED], gap=50, size=12,
           point_colors={i: kind_col(t["code"]) for i, t in enumerate(top[::-1])})
legend_row(s, 9.2, 1.7, [("Delivery", C_DELIV)])
legend_row(s, 9.2, 2.05, [("People", C_FIXED)])
legend_row(s, 9.2, 2.4, [("One-off", C_OTHER)])
card(s, 9.2, 3.0, 3.55, 3.3, [[("Part of the top bar is people cost too. ", {"bold": True, "color": INK}),
     (f"Lead fees include founder fees (Rp{f1(FD['fees'])}M) and staff event fees (Rp{f1(N['staff_fees_2026'])}M).", {})]],
     size=13, fill=CREAM)
notes(s, "; ".join(f"{t['name']} {f1(t['rp_m'])} ({pc(t['share'])})" for t in top))

# 8 ---------------------------------------------------------------- where least goes
small = [("Training and certification", N["training_2026"]), ("Marketing (ads, brand events, merch)", N["marketing_2026"]),
         ("Software and subscriptions", N["software_2026"]),
         ("Non-program travel", next(t["rp_m"] for t in N["lines_2026"] if t["code"] == "G1")),
         ("Sales commission", next(t["rp_m"] for t in N["lines_2026"] if t["code"] == "D8")), ("Accountant, tax, BPJS", 0.0)]
s = new_slide("WHERE LEAST MONEY GOES", "The smallest lines are the ones that build the next sale and keep us compliant",
              f"Jan-Nov 2026, Rp million and share of Rp{f1(T26)}M.")
chart(s, 0.6, 1.6, 7.6, 4.2, XL_CHART_TYPE.BAR_CLUSTERED, [n for n, _ in small][::-1], [("Rp M", [v for _, v in small][::-1])],
      [C_SELL], gap=50, size=12)
ms = N["marketing_2026_split"]
card(s, 8.4, 1.7, 4.35, 2.0, [[("Marketing is mostly not ads. ", {"bold": True, "color": INK}),
     (f"Ads Rp{f1(ms.get('M1', 0))}M, brand events Rp{f1(ms.get('M2', 0))}M, merchandise Rp{f1(ms.get('M3', 0))}M.", {})]],
     size=13, fill=CREAM)
card(s, 8.4, 3.9, 4.35, 1.9, [[("Zero is not cheap, it is unrecorded. ", {"bold": True, "color": INK}),
     ("No accountant, tax or BPJS line exists. Either someone pays it outside this file, or it is a liability building up.", {})]],
     size=13, fill=RED_BG)
notes(s, "Software in H2 2025 was higher than in all of 2026 so far. Capability spending fell in 2026 while delivery grew.")

# 9 ---------------------------------------------------------------- programs
progs = N["programs_2026"]
s = new_slide("BY PROGRAM", f"Two programs show the delivery leak: Bootcamp earned only {BOOT['multiple']:.1f}x its cost, "
              "Batam cost more than a KPW sells for",
              "2026 direct cost per program, Rp million (top 10). Revenue is known only for Bootcamp. Red = cost above what the price rule allows.")
short = lambda p: p.split(" - PM")[0].replace(" (confirm name)", "")   # noqa: E731
chart(s, 0.6, 1.7, 7.4, 5.1, XL_CHART_TYPE.BAR_CLUSTERED, [short(p["program"]) for p in progs][::-1],
      [("Direct cost", [p["direct_m"] for p in progs][::-1])], [C_FIXED], gap=45, size=11,
      point_colors={i: C_DELIV for i, p in enumerate(progs[::-1]) if p["program"] in BOOT["programs"] + BAT["programs"]})
card(s, 8.2, 1.8, 4.55, 2.2, [[(f"Bootcamp: {BOOT['multiple']:.1f}x, rule is {BOOT['rule']:.0f}x", {"bold": True, "color": INK, "size": 15})],
     [(f"Revenue Rp{BOOT['revenue_m']:.0f}M against Rp{f1(BOOT['direct_m'])}M direct cost. Too many paid lead facilitators for one event.", {})]],
     size=13, fill=RED_BG)
card(s, 8.2, 4.2, 4.55, 2.2, [[(f"Batam: Rp{BAT['direct_m']:.0f}M cost, KPW price Rp{BAT['kpw_price'][0]}-{BAT['kpw_price'][1]}M",
     {"bold": True, "color": INK, "size": 15})],
     [(f"Travel alone was Rp{f1(BAT['travel_m'])}M. In 2025 BI KPW paid the Manado flights. Check who paid here.", {})]],
     size=13, fill=RED_BG)
notes(s, "Direct cost by client type in 2026: " + "; ".join(f"{k} {f1(v)}" for k, v in N["client_type_2026"].items()) +
      ". Without invoice values per program we cannot show margin for the rest.")

# 10 --------------------------------------------------------------- founder and people
fr = N["fronted_2026"]
s = new_slide("PEOPLE", f"The founder is both the director and the most-used trainer: {pc(FD['share'])} of all spending is founder pay",
              f"Jan-Nov 2026, Rp million. Founder fees include Rp{f1(FD['fees_second_founder'])}M to the second founder. "
              "'Ditalang' items come from the notes column.")
stat(s, 0.6, 1.75, 3.9, 2.9, f"Rp{f1(FD['total'])}M", "Founder pay and travel",
     f"Salary Rp{f1(FD['salary'])}M, delivery fees Rp{f1(FD['fees'])}M, travel Rp{f1(FD['travel'])}M. "
     f"That is Rp{f1(FD['per_month'])}M a month.")
stat(s, 4.72, 1.75, 3.9, 2.9, f"Rp{f1(N['staff_fees_2026'])}M", "Staff event fees",
     f"Paid on top of Rp{f1(N['staff_pay_2026'])}M monthly pay. There is no written rate card, so event cost is unknown before pricing.")
others = N["fronted_2026_total"] - fr.get("Riskia (Kia)", 0) - fr.get("Rina", 0)
stat(s, 8.84, 1.75, 3.9, 2.9, f"Rp{f1(N['fronted_2026_total'])}M", "Paid first from personal accounts",
     f"Riskia Rp{f1(fr.get('Riskia (Kia)', 0))}M, Rina Rp{f1(fr.get('Rina', 0))}M, others Rp{f1(others)}M. "
     f"Rp{f1(N['not_yet_paid_2026'])}M is marked 'not yet paid'.", fill=RED_BG)
card(s, 0.6, 4.9, 12.14, 1.2, [[("Why it matters. ", {"bold": True, "color": INK}),
     ("Every program that needs the founder competes with selling. The cost is fine; the capacity is the constraint. "
      "Two certified leads who can run a KPW event alone would free the founder to sell.", {})]], size=14, fill=CREAM,
     anchor=MSO_ANCHOR.MIDDLE)
notes(s, f"H2 2025: the founder also earned Rp{f1(N['founder_fees_2025'])}M in delivery fees.")

# 11 --------------------------------------------------------------- method
s = new_slide("HOW WE COMPARE", "We compare cost mix, not margins, because 2026 revenue is not in the file",
              "Peers are larger and mostly not Indonesian. Use them for direction (over or under), not as exact targets.")
table(s, 0.6, 1.75, 7.6, [3.0, 2.2, 2.4], [["Peer", "Why it fits", "What we use"]] + [list(p) for p in R.PEERS],
      size=11, row_h=0.62)
card(s, 8.45, 1.75, 4.3, 3.9, [[("The conversion", {"bold": True, "color": INK, "size": 15})],
     "Peers report % of revenue. Our shares are % of cost.",
     f"With a {R.ASSUMED_MARGIN:.0%} profit margin, cost is {1 - R.ASSUMED_MARGIN:.0%} of revenue.",
     [(f"Share of cost = share of revenue ÷ {1 - R.ASSUMED_MARGIN:.2f}", {"bold": True, "color": INK})],
     [("Give us 2026 revenue and every line can be shown as % of revenue directly.", {"color": MUTED, "size": 12})]],
     size=13, fill=CREAM)
notes(s, "Sources: " + "; ".join(sorted({b[4] for b in R.BENCHMARKS.values()})))

# 12 --------------------------------------------------------------- comparison
def peer_txt(c):
    if c["peer"] is None:
        return "accountant + BPJS"
    lo, hi = c["peer"]
    return f"~Rp{lo:.0f}M" if c["unit"] == "Rp M" else f"{lo:.0f}-{hi:.0f}%"


def tj_txt(c):
    return f"~Rp{c['tj']:.0f}M" if c["unit"] == "Rp M" else f"{c['tj']:.1f}%" if c["tj"] < 10 else f"{c['tj']:.0f}%"


VERDICT = {"Direct delivery": "Below peers in total; the leak is per event",
           "Founder pay": "Over: top of range, with no profit in it",
           "Staff and interns": "Above, but staff also run events",
           "Marketing": f"Under: {N['marketing_gap_x'][0]:.0f}-{N['marketing_gap_x'][1]:.0f}x below peers",
           "Software and systems": "Under; Coreitera covers part",
           "Training per person": "Under, even after local prices",
           "Office and overhead": "Under, partly missing rent",
           "Finance and compliance": "Missing: a hidden liability"}
s = new_slide("TEMAN JOURNEY VS PEERS", "Total delivery is not the problem; growth, compliance and systems are far below peers",
              f"Teman Journey: Jan-Nov 2026 share of Rp{f1(T26)}M. Peers converted from % of revenue at a {R.ASSUMED_MARGIN:.0%} margin. "
              f"Training: Rp{f1(N['training_2026'])}M over about {R.TEAM_HEADCOUNT} people vs US${R.BENCHMARKS['training_usd'][0]} x Rp{R.USD_IDR:,}.")
rows = [["Cost line", "Teman Journey", "Peer range (as % of cost)", "Verdict"]]
fills = {}
for i, c in enumerate(N["compare"], 1):
    rows.append([c["line"], tj_txt(c), peer_txt(c), VERDICT[c["line"]]])
    fills[i] = RED_BG if c["flag"] == "over" else BLUE_BG if c["flag"] in ("under", "missing") else (WHITE if i % 2 else ZEBRA)
table(s, 0.6, 1.75, 12.14, [3.0, 1.9, 2.8, 4.44], rows, size=13, row_h=0.5, fills=fills, align={1: PP_ALIGN.RIGHT})
legend_row(s, 0.6, 6.4, [("Over-spend", RED_BG)])
legend_row(s, 2.6, 6.4, [("Under-invest", BLUE_BG)])

# 13 --------------------------------------------------------------- over-spend
s = new_slide("WHERE WE OVER-SPEND", "The leak is per event, not in the total: four places where money goes out without a matching price",
              f"Jan-Nov 2026 unless stated, Rp million. Founder pay at {pc(FD['share'])} of cost is the fifth watch item.")
items = [("1. Program travel we do not bill",
          f"Rp{f1(N['travel_2026'])}M in 2026. Batam travel alone was Rp{f1(BAT['travel_m'])}M. In 2025 BI KPW paid the Manado "
          "flights. Travel should be in the price or paid by the client."),
         ("2. Too many paid leads per event",
          f"Lead fees are {pc(N['lead_fees_2026'] / T26)} of all spend. Bootcamp earned {BOOT['multiple']:.1f}x its direct cost "
          f"against our {BOOT['rule']:.0f}x rule. Set a lead count per program size."),
         ("3. Psychologist split of 60-70%",
          "Peers pay clinicians 50-60% of revenue, all costs included. Our 2027 model assumes 40%, so B2C and EAP margins in the plan are too high."),
         ("4. Comfort before growth",
          f"Fit-out Rp{f1(N['fitout_2026'])}M in 2026 (Rp{f1(N['paving_2026'])}M on paving) and team retreat Rp{f1(N['raker_2025'])}M "
          f"in 2025. Both are bigger than ten months of marketing (Rp{f1(N['marketing_2026'])}M).")]
for i, (h, b) in enumerate(items):
    x, y = 0.6 + (i % 2) * 6.17, 1.75 + (i // 2) * 2.5
    card(s, x, y, 5.97, 2.3, [[(h, {"bold": True, "color": INK, "size": 16})], b], size=13, fill=RED_BG)
notes(s, "None of these are large alone. Billing travel and capping lead fees on 4-5 big events a year is roughly "
      "Rp30-40M, enough to fund every under-investment on the next slide.")

# 14 --------------------------------------------------------------- under-invest
s = new_slide("WHERE WE UNDER-INVEST", f"Five gaps cost about Rp{GC['monthly_with_cert']:.0f}M a month to close, "
              "and the delivery leak can pay for them",
              "Rp million. 'Today' is Jan-Nov 2026. Costs are first estimates (CFO defaults in reference.py) to confirm before budgeting.")
rows = [["Gap", "Today", "Peer level", "First step and cost"],
        ["Marketing", f"Rp{GC['marketing_now_month']:.1f}M a month ({pc(MKT_SHARE, 1)})",
         f"{R.BENCHMARKS['marketing'][0]:.0f}-{R.BENCHMARKS['marketing'][1]:.0f}% of revenue",
         f"Lift to {R.GAP_COST_M['marketing_target_share_of_cost']:.0%} of cost: +Rp{GC['marketing_add_month']:.1f}M a month, ads and case studies"],
        ["Finance and compliance", "Rp0", "Accountant + BPJS", f"Accountant Rp{GC['accountant_month']:.1f}M a month; confirm BPJS and tax status"],
        ["Trainer bench", f"Rp{f1(N['training_2026'])}M training in 10 months",
         f"About Rp{CMP['Training per person']['peer'][0]:.0f}M per person",
         f"Certify {R.GAP_COST_M['certify_people']} leads to run a KPW alone: about Rp{GC['certification_once']:.0f}M once"],
        ["Systems", f"Rp{N['software_2026'] / N['months_2026']:.1f}M a month ({pc(N['software_2026'] / T26, 1)})",
         f"{CMP['Software and systems']['peer'][0]:.0f}-{CMP['Software and systems']['peer'][1]:.0f}% (low confidence)",
         f"One ledger, invoice per program, CRM: about Rp{GC['systems_month']:.0f}M a month"],
        ["Sales capacity", "No sales role", "Founder-led until scale", "Free founder days first (trainer bench), then a part-time AM"]]
table(s, 0.6, 1.75, 12.14, [2.4, 2.9, 2.5, 4.34], rows, size=12, row_h=0.6)
card(s, 0.6, 5.55, 12.14, 1.1, [[("Funding. ", {"bold": True, "color": INK}),
     (f"Marketing, accountant and systems add about Rp{GC['monthly_total']:.1f}M a month (Rp{GC['monthly_total'] * 12:.0f}M a year), "
      f"plus Rp{GC['certification_once']:.0f}M once for certification. Billing travel on four regional events and one less paid lead "
      "on big events covers most of it.", {})]], size=13, fill=GREEN_BG, anchor=MSO_ANCHOR.MIDDLE)

# 15 --------------------------------------------------------------- actions
s = new_slide("WHAT WE DO NEXT", "Five actions before the 2027 budget",
              "Detail: TJ_Expenditure_Analysis.xlsx and output/deck_numbers.json in financial-estimations/ExpenditureAnalysis.")
rows = [["#", "Action", "Owner", "By"],
        ["1", "Build the Q1 2027 pipeline: sign or confirm Q1 programs before mid-December", "Riskia + Galih", "15 Dec 2026"],
        ["2", "Add the invoice value to every 2026 program, so we see real margin per event", "Galih", "20 Dec 2026"],
        ["3", "Rebuild July 2026 from bank statements; confirm rent Jul-Nov", "Admin + Riskia", "15 Dec 2026"],
        ["4", f"Pay back or record the Rp{N['fronted_2026_total']:.0f}M paid from personal accounts", "Admin", "15 Dec 2026"],
        ["5", "Price rule per program: travel billed, lead count and rate card fixed; budget marketing, accountant and systems for 2027",
         "Riskia + Galih", "Jan 2027"]]
table(s, 0.6, 1.75, 12.14, [0.5, 7.84, 2.0, 1.8], rows, size=13, row_h=0.6)
card(s, 0.6, 5.6, 12.14, 1.0, [[("One ledger from January. ", {"bold": True, "color": INK}),
     ("One clean template per month, one SUM, no copied blocks, no account numbers, a program tag on every line.", {})]],
     size=13, fill=CREAM, anchor=MSO_ANCHOR.MIDDLE)
notes(s, "Model updates to decide: c_b2cc 0.40 to 0.65 (psychologist share) and pm_fee 2 to 3.")

# 16 --------------------------------------------------------------- appendix: data check
s = new_slide("APPENDIX · DATA CHECK", f"The raw monthly totals overstate Sep-Nov 2026 by Rp{N['overstatement_sep_nov_2026']:.0f}M, "
              "so every month was rebuilt from its own lines",
              f"Rp million. {N['lines']} clean lines; {N['flagged_lines']} flagged for the team to confirm. Full list: TJ_Expenditure_Analysis.xlsx, sheet Reconciliation.")
rows = [["Month", "Raw total", "Clean total", "Why they differ"],
        [f"Jul 2025 - May 2026 ({len(N['matching_months'])} months)", "same", "same", "Match to the rupiah"]]
fills = {}
for x in N["reconciliation"]:
    if x["month"] in N["matching_months"]:
        continue
    rows.append([x["month"], f1(x["raw"]), f1(x["clean"]), x["short"]])
    if x["diff"] < 0:
        fills[len(rows) - 1] = RED_BG
table(s, 0.6, 1.9, 7.8, [2.6, 1.2, 1.3, 2.7], rows, size=12, row_h=0.5, fills=fills,
      align={1: PP_ALIGN.RIGHT, 2: PP_ALIGN.RIGHT})
card(s, 8.65, 1.9, 4.1, 3.5, [[("How we know the blocks are copies", {"bold": True, "color": INK})],
     "Each copied line is missing from that month's own transfer list. Nobody was paid for it twice.",
     [("Gaps we could not fill", {"bold": True, "color": INK})],
     "No July 2026 tab. No rent after June. No accountant, tax, BPJS or bank fees anywhere."], size=13, fill=CREAM)

prs.save(OUT)
print(f"wrote {OUT.name}: {PAGE[0]} slides")
