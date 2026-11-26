"""Builds SocialMediaTracking/TJ_Growth_View_2026.xlsx: one view of B2B volume, B2C audience and B2C counseling.
Monthly data is pulled from the raw exports (no client names). Every total and ratio is an Excel formula.
Run: python -I analysis/build_growth_view.py, then recalc with the xlsx skill's recalc.py."""
import sys, pathlib; sys.path.insert(0, str(pathlib.Path(__file__).parent))
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from load import load
from ads import spend
from funnel import leads
from counseling import b2c, tracker
from organic import quarterly, join_months

OUT = pathlib.Path(__file__).resolve().parents[1] / "TJ_Growth_View_2026.xlsx"
YEAR = 2026
MON = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

# ---------- data ----------
posts = load(); posts = posts[posts.published.dt.year == YEAR]; posts["m"] = posts.published.dt.month
pm = posts.groupby("m").agg(posts=("views", "size"), views=("views", "sum"), reach=("reach", "sum"), follows=("follows", "sum"))
ads = spend(); ads = ads[(~ads.topup) & (ads.date.dt.year == YEAR)]
am = ads.groupby(ads.date.dt.month).amount.sum()
L = leads(); L = L[L.date.dt.year == YEAR]; L["m"] = L.date.dt.month
ig = L[L.source.astype(str).eq("Instagram")]
lm_all, lm_ig = L.groupby("m").size(), ig.groupby("m").size()
lm_igform = ig[ig.form.eq("Ya")].groupby("m").size()
c = b2c(); cm = c.groupby("month").agg(rows=("paid", "size"), paid=("paid", "sum"), revenue=("price", "sum"), share=("tj_share", "sum"))
t = tracker(); t["m"] = t.month.str.strip().map(lambda x: ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus",
                                                            "September", "Oktober", "November", "Desember"].index(x) + 1)
ig_paid = t[(t.source == "Instagram") & t.paid].groupby("m").size()
g = lambda s, m: int(s.get(m, 0)) if pd.notna(s.get(m, 0)) else 0

# ---------- styles ----------
F = "Arial"
H = Font(name=F, bold=True, color="FFFFFF"); HF = PatternFill("solid", fgColor="1F2A44")
T = Font(name=F, bold=True, size=14); B = Font(name=F, bold=True); N = Font(name=F)
BLUE = Font(name=F, color="0000FF"); GREEN = Font(name=F, color="008000"); GREY = Font(name=F, italic=True, color="666666")
YEL = PatternFill("solid", fgColor="FFFF00"); SEC = PatternFill("solid", fgColor="E8D4AC")
thin = Border(bottom=Side(style="thin", color="BBBBBB"))
RP = '#,##0;(#,##0);"-"'; RPK = '#,##0,"k";(#,##0,"k");"-"'; PCT = '0.0%;(0.0%);"-"'; X = '0.0"x";(0.0"x");"-"'; INT = '#,##0;(#,##0);"-"'
wb = Workbook()

def header(ws, row, labels, widths=None):
    for i, l in enumerate(labels, 1):
        cl = ws.cell(row, i, l); cl.font = H; cl.fill = HF; cl.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[row].height = 32
    if widths:
        for i, w in enumerate(widths, 1): ws.column_dimensions[ws.cell(1, i).column_letter].width = w

# ---------- Inputs ----------
inp = wb.active; inp.title = "Inputs"
inp["A1"] = "Inputs and assumptions"; inp["A1"].font = T
inp["A2"] = "Blue = number you can change. Yellow = estimate, replace with the real number. Every other sheet reads from here."; inp["A2"].font = GREY
header(inp, 4, ["Key", "Item", "Value", "Unit", "Status", "Source"], [14, 52, 14, 14, 18, 60])
rows = [
    ("TJ_SHARE", "TJ share of a B2C counseling price", 0.40, "%", "Known", "Tracker: TJ keeps 40% (+Rp17k admin fee)"),
    ("ROAS_RULE", "Minimum return on ad spend (TJ share / ad cost)", 1.7, "x", "Your rule", "Company-wide pricing rule"),
    ("TEL_PRICE", "Telering price per participant used when no invoice", 311000, "Rp", "Estimate", "Midpoint of Flash Rp242k and Deep Rp380k (Telering proposal)"),
    ("SIB_PRICE", "BI Sibolga value per session used when no invoice", 0, "Rp", "Estimate", "Unknown: EAP package not on file. Fill from the invoice"),
    ("FOLLOW_TARGET", "Target cost per new follower", 1500, "Rp", "Your plan - confirm", "Placeholder; set after a follower-objective test"),
    ("B2B_TARGET", "Target B2B sessions per month", 20, "sessions", "Your plan - confirm", "Placeholder; about one Telering-size batch a month"),
]
for i, r in enumerate(rows, 5):
    for j, v in enumerate(r, 1):
        cl = inp.cell(i, j, v); cl.font = N
    cl = inp.cell(i, 3); cl.font = BLUE
    cl.number_format = PCT if r[3] == "%" else (X if r[3] == "x" else RP)
    if r[4] != "Known": cl.fill = YEL
NAME = {r[0]: f"Inputs!$C${i}" for i, r in enumerate(rows, 5)}

# ---------- B2B ----------
b = wb.create_sheet("B2B_Engagements")
b["A1"] = "B2B counseling engagements (company pays)"; b["A1"].font = T
b["A2"] = "One row per engagement or batch. Add new rows above the total. Fill 'Actual revenue' from the invoice; until then the estimate is used."; b["A2"].font = GREY
header(b, 4, ["Client", "Month (1-12)", "What", "Sessions", "Price per session (Rp)", "Actual revenue (Rp)", "Revenue used (Rp)", "Basis", "Repeat client?"],
       [26, 12, 44, 11, 18, 18, 18, 11, 12])
eng = [("BI KPw Sibolga", 1, "EAP counseling vouchers, online", 3, NAME["SIB_PRICE"], "No"),
       ("Telering (batch 1)", 6, "MHCU: tests, review, report, online counseling", 20, NAME["TEL_PRICE"], "No"),
       ("Telering (batch 2)", 11, "MHCU: same package", 21, NAME["TEL_PRICE"], "Yes")]
for i, (cl_, m, what, n, price, rep) in enumerate(eng, 5):
    b.cell(i, 1, cl_).font = BLUE; b.cell(i, 2, m).font = BLUE; b.cell(i, 3, what).font = BLUE; b.cell(i, 4, n).font = BLUE
    b.cell(i, 5, f"={price}").font = GREEN; b.cell(i, 5).number_format = RP
    a = b.cell(i, 6); a.fill = YEL; a.font = BLUE; a.number_format = RP
    b.cell(i, 7, f'=IF(F{i}="",D{i}*E{i},F{i})').number_format = RP
    b.cell(i, 8, f'=IF(F{i}="","Estimate","Actual")')
    b.cell(i, 9, rep).font = BLUE
for i in range(8, 14):  # spare rows
    b.cell(i, 6).fill = YEL
    b.cell(i, 7, f'=IF(F{i}="",D{i}*E{i},F{i})').number_format = RP
    b.cell(i, 8, f'=IF(AND(A{i}<>"",F{i}=""),"Estimate",IF(F{i}<>"","Actual",""))')
BT = 14
b.cell(BT, 1, "Total").font = B; b.cell(BT, 4, f"=SUM(D5:D{BT-1})").font = B; b.cell(BT, 7, f"=SUM(G5:G{BT-1})").font = B
b.cell(BT, 7).number_format = RP
b.cell(BT, 9, f'=COUNTIF(I5:I{BT-1},"Yes")').font = B
b["A16"] = "Head count to confirm: the Q4 KPI Partnership sheet says 25 for Telering; Galih counted 20 + 21."; b["A16"].font = GREY
B2B_RANGE = f"B2B_Engagements!$B$5:$B${BT-1}"

# ---------- Monthly ----------
m = wb.create_sheet("Monthly")
m["A1"] = f"Monthly view {YEAR}: B2B volume, B2C audience, B2C counseling"; m["A1"].font = T
m["A2"] = "Blue = data from the raw exports (rebuild with analysis/build_growth_view.py, or type next month's numbers in). Black = formulas. November is to the 25th."; m["A2"].font = GREY
cols = [  # (header, kind, value-or-formula, fmt)
    ("Month", "lab", None, None),
    # Paid
    ("Ad spend (Rp)", "data", lambda k: g(am, k), RP),
    # B2B volume engine
    ("B2B sessions", "f", lambda r, k: f"=SUMIFS(B2B_Engagements!$D$5:$D${BT-1},{B2B_RANGE},{k})", INT),
    ("B2B revenue (Rp)", "f", lambda r, k: f"=SUMIFS(B2B_Engagements!$G$5:$G${BT-1},{B2B_RANGE},{k})", RP),
    # B2C audience engine
    ("Posts", "data", lambda k: g(pm.posts, k), INT),
    ("Views", "data", lambda k: g(pm.views, k), INT),
    ("Reach (sum of posts)", "data", lambda k: g(pm.reach, k), INT),
    ("Follows from posts", "data", lambda k: g(pm.follows, k), INT),
    ("Follows per 1k reach", "f", lambda r, k: f"=IF(G{r}=0,0,H{r}/G{r}*1000)", "0.0"),
    ("Ad spend per follow (Rp)", "f", lambda r, k: f"=IF(H{r}=0,0,B{r}/H{r})", RP),
    # B2C counseling engine
    ("IG chats (leads recap)", "data", lambda k: g(lm_ig, k), INT),
    ("IG forms filled", "data", lambda k: g(lm_igform, k), INT),
    ("B2C paid sessions", "data", lambda k: g(cm.paid, k), INT),
    ("of which from Instagram", "data", lambda k: g(ig_paid, k), INT),
    ("B2C revenue (Rp)", "data", lambda k: g(cm.revenue, k), RP),
    ("TJ share of B2C (Rp)", "data", lambda k: g(cm.share, k), RP),
    ("Ad spend per IG chat (Rp)", "f", lambda r, k: f"=IF(K{r}=0,0,B{r}/K{r})", RP),
    ("TJ share / ad spend", "f", lambda r, k: f"=IF(B{r}=0,0,P{r}/B{r})", X),
    # mix
    ("B2B share of all counseling sessions", "f", lambda r, k: f"=IF(C{r}+M{r}=0,0,C{r}/(C{r}+M{r}))", PCT),
]
header(m, 4, [c_[0] for c_ in cols], [10] + [14] * (len(cols) - 1))
groups = [(2, 2, "PAID"), (3, 4, "B2B VOLUME"), (5, 10, "B2C AUDIENCE"), (11, 18, "B2C COUNSELING"), (19, 19, "MIX")]
for a_, z, lab in groups:
    m.cell(3, a_, lab).font = B
    for j in range(a_, z + 1): m.cell(3, j).fill = SEC
for idx, k in enumerate(range(1, 13)):
    r = 5 + idx
    m.cell(r, 1, MON[idx]).font = N
    for j, (hd, kind, fn, fmt) in enumerate(cols[1:], 2):
        if kind == "data":
            v = fn(k) if k <= 11 else None
            cl = m.cell(r, j, v); cl.font = BLUE
        else:
            cl = m.cell(r, j, fn(r, k))
        cl.number_format = fmt
MT = 17
m.cell(MT, 1, "YTD").font = B
for j, (hd, kind, fn, fmt) in enumerate(cols[1:], 2):
    L_ = m.cell(1, j).column_letter
    if kind == "data" or j in (3, 4):
        m.cell(MT, j, f"=SUM({L_}5:{L_}16)")
    m.cell(MT, j).font = B; m.cell(MT, j).number_format = fmt
for j, f in {9: "=IF(G17=0,0,H17/G17*1000)", 10: "=IF(H17=0,0,B17/H17)", 17: "=IF(K17=0,0,B17/K17)",
             18: "=IF(B17=0,0,P17/B17)", 19: "=IF(C17+M17=0,0,C17/(C17+M17))"}.items():
    m.cell(MT, j, f)
m.freeze_panes = "B5"
m["A19"] = "Notes"; m["A19"].font = B
notes = ["Follows from posts = follows Meta credits to a post. It is not net follower growth (that needs the monthly follower count from the Audiens tab).",
         "Ad spend = actual Meta charges, top-ups excluded, VAT treatment unconfirmed.",
         "B2C = individuals paying for themselves (ledger Jan-Sep + tracker from Oct). Company-paid sessions sit in B2B_Engagements.",
         "'of which from Instagram' is known only from October (tracker). Earlier months show 0 because the source was not recorded."]
for i, n_ in enumerate(notes, 20): m.cell(i, 1, n_).font = GREY

# ---------- Summary ----------
s = wb.create_sheet("Summary", 0)
s["A1"] = f"TJ growth view {YEAR}: where volume and audience come from"; s["A1"].font = T
s["A2"] = "Strategy: grow B2B volume; use B2C social media to build audience (followers) that B2B buyers check. All numbers are formulas from the other sheets."; s["A2"].font = GREY
s.column_dimensions["A"].width = 46; s.column_dimensions["B"].width = 18; s.column_dimensions["C"].width = 18; s.column_dimensions["D"].width = 60
header(s, 4, ["Measure", "YTD", "Target / rule", "How to read it"])
def sec(r, t_):
    s.cell(r, 1, t_).font = B
    for j in range(1, 5): s.cell(r, j).fill = SEC
lines = [
    ("sec", "A. B2B VOLUME (main engine)"),
    ("B2B counseling sessions", "=Monthly!C17", None, INT, "Company-paid sessions (EAP, MHCU batches)."),
    ("B2B average sessions per month", "=Monthly!C17/COUNT(Monthly!B5:B16)", f"={NAME['B2B_TARGET']}", "0.0", "Target is a placeholder in Inputs."),
    ("B2B revenue (Rp)", "=Monthly!D17", None, RP, "Estimate until invoices are filled in B2B_Engagements."),
    ("Engagements / repeat engagements", f"=COUNTA(B2B_Engagements!A5:A{BT-1})&\" / \"&B2B_Engagements!I{BT}", None, None, "Repeat = same client buys again (Telering)."),
    ("sec", "B. B2C AUDIENCE (followers for B2B proof)"),
    ("Follows from posts", "=Monthly!H17", None, INT, "What B2B buyers ask about. Add net follower count when available."),
    ("Ad spend per follow (Rp)", "=Monthly!J17", f"={NAME['FOLLOW_TARGET']}", RP, "All ad spend / follows. Most ads were not follower campaigns, so this is a ceiling."),
    ("Follows per 1k reach", "=Monthly!I17", None, "0.0", "Content quality: how many viewers decide to follow."),
    ("sec", "C. B2C COUNSELING (keep, but not through ads)"),
    ("B2C paid sessions", "=Monthly!M17", None, INT, "Individuals paying for themselves."),
    ("of which from Instagram (Oct onward)", "=Monthly!N17", None, INT, "Paying clients come from word of mouth, Google, website."),
    ("B2C revenue (Rp)", "=Monthly!O17", None, RP, ""),
    ("TJ share / ad spend", "=Monthly!R17", f"={NAME['ROAS_RULE']}", X, "Below the rule: ads do not pay for themselves through counseling."),
    ("Ad spend per IG chat (Rp)", "=Monthly!Q17", None, RP, "Chats rarely become paid sessions."),
    ("sec", "D. MIX"),
    ("B2B share of all counseling sessions", "=Monthly!S17", None, PCT, "Above 50% means B2B already carries counseling volume."),
    ("Total ad spend (Rp)", "=Monthly!B17", None, RP, ""),
]
r = 5
for ln in lines:
    if ln[0] == "sec": sec(r, ln[1]); r += 1; continue
    lab, f, tgt, fmt, note = ln
    s.cell(r, 1, lab).font = N; c_ = s.cell(r, 2, f); c_.font = GREEN
    if fmt: c_.number_format = fmt
    if tgt:
        t_ = s.cell(r, 3, tgt); t_.font = GREEN; t_.number_format = fmt
    s.cell(r, 4, note).font = GREY
    for j in range(1, 5): s.cell(r, j).border = thin
    r += 1
s.cell(r + 1, 1, "Green = pulled from another sheet. Change assumptions only in Inputs, data only in Monthly (blue) and B2B_Engagements.").font = GREY

# ---------- Organic ----------
o = wb.create_sheet("Organic_Growth", 3)
o["A1"] = "Organic vs boosted growth, and how many followers we keep"; o["A1"].font = T
o["A2"] = ("Boosted = a post with reach of 5,000 or more (proxy: the export has no paid/organic split per post). "
           "Blue = data from exports. Black = formulas."); o["A2"].font = GREY
header(o, 4, ["Quarter", "Organic posts", "Organic reach", "Organic follows", "Boosted posts", "Boosted reach", "Boosted follows",
              "Organic follows per 1k reach", "Boosted follows per 1k reach", "Organic share of follows", "Organic reach per post"],
       [10, 11, 13, 13, 11, 13, 13, 15, 15, 14, 14])
q = quarterly()
for i, (qt, rw) in enumerate(q.iterrows(), 5):
    o.cell(i, 1, str(qt))
    for j, v in enumerate([rw[("posts", "organic")], rw[("reach", "organic")], rw[("follows", "organic")],
                           rw[("posts", "boosted")], rw[("reach", "boosted")], rw[("follows", "boosted")]], 2):
        c_ = o.cell(i, j, float(v)); c_.font = BLUE; c_.number_format = INT
    o.cell(i, 8, f"=IF(C{i}=0,0,D{i}/C{i}*1000)").number_format = "0.0"
    o.cell(i, 9, f"=IF(F{i}=0,0,G{i}/F{i}*1000)").number_format = "0.0"
    o.cell(i, 10, f"=IF(D{i}+G{i}=0,0,D{i}/(D{i}+G{i}))").number_format = PCT
    o.cell(i, 11, f"=IF(B{i}=0,0,C{i}/B{i})").number_format = INT
qe = 4 + len(q)
o.cell(qe + 1, 1, "Total").font = B
for j in range(2, 8):
    L_ = o.cell(1, j).column_letter; o.cell(qe + 1, j, f"=SUM({L_}5:{L_}{qe})").number_format = INT; o.cell(qe + 1, j).font = B
for j, f in {8: f"=IF(C{qe+1}=0,0,D{qe+1}/C{qe+1}*1000)", 9: f"=IF(F{qe+1}=0,0,G{qe+1}/F{qe+1}*1000)",
             10: f"=IF(D{qe+1}+G{qe+1}=0,0,D{qe+1}/(D{qe+1}+G{qe+1}))", 11: f"=IF(B{qe+1}=0,0,C{qe+1}/B{qe+1})"}.items():
    o.cell(qe + 1, j, f).font = B; o.cell(qe + 1, j).number_format = ["0.0", "0.0", PCT, INT][j - 8]
o.cell(qe + 2, 1, "2026 views from the account overview (Jan to 24 Nov): organic 610,209, from ads 575,747. 2025: 149,322, all organic.").font = GREY

r0 = qe + 4
o.cell(r0, 1, "Followers and unfollows (Instagram data download, 26 Aug - 23 Nov 2026)").font = B
header(o, r0 + 1, ["Measure", "Value", "", "", "", "Source"])
facts = [("Followers on 23 Nov", 3843), ("Follows in the 90 days", 1040), ("Unfollows in the 90 days", 231),
         ("Followers at start of window", None), ("Net growth", None), ("Unfollows per follow", None),
         ("Of the 1,040 new followers, still following on 24 Nov", 884), ("New followers kept", None),
         ("Unfollows per month as % of the follower base", None),
         ("Accounts reached that were followers", 0.011), ("Accounts that interacted that were followers", 0.067),
         ("Profile visits", 7327), ("External link taps", 498)]
for i, (lab, v) in enumerate(facts, r0 + 2):
    o.cell(i, 1, lab); c_ = o.cell(i, 2, v)
    if v is not None: c_.font = BLUE
    c_.number_format = PCT if isinstance(v, float) else INT
    o.cell(i, 6, ("raw/IG_followers_by_join_month_2026-11-24.csv (Aug 26 onward)" if v == 884 else "raw/IG_account_insights_2026-08-26_2026-11-23.csv")
               if v is not None else "formula").font = GREY
R = r0 + 2
o.cell(R + 3, 2, f"=B{R}-B{R+1}+B{R+2}"); o.cell(R + 4, 2, f"=B{R+1}-B{R+2}")
o.cell(R + 5, 2, f"=IF(B{R+1}=0,0,B{R+2}/B{R+1})").number_format = PCT
o.cell(R + 7, 2, f"=IF(B{R+1}=0,0,B{R+6}/B{R+1})").number_format = PCT
o.cell(R + 8, 2, f"=IF(B{R+3}+B{R}=0,0,B{R+2}/3/((B{R+3}+B{R})/2))").number_format = PCT
r1 = R + len(facts) + 1
o.cell(r1, 1, "Correction: the 563/567 'Instagram followers' value in the Business Suite Audience export is not the follower count. The earlier 67% unfollow estimate built on it is withdrawn.").font = GREY

r2 = r1 + 2
o.cell(r2, 1, "Current followers by the month they followed (people who later unfollowed are not counted)").font = B
header(o, r2 + 1, ["Month", "Current followers who joined", "Cumulative", "Ad spend (Rp)", "Ad spend per kept follower (Rp)"])
jm = join_months(); jm = jm[jm.join_month >= "2025-01"]
ads_all = spend(); ads_all = ads_all[~ads_all.topup]; ads_by = ads_all.groupby(ads_all.date.dt.to_period("M").astype(str)).amount.sum()
base = int(join_months().query("join_month < '2025-01'").current_followers_who_joined.sum())
for i, rw in enumerate(jm.itertuples(), r2 + 2):
    o.cell(i, 1, rw.join_month); o.cell(i, 2, int(rw.current_followers_who_joined)).font = BLUE
    o.cell(i, 3, f"={base}+SUM(B${r2+2}:B{i})" if i == r2 + 2 else f"=C{i-1}+B{i}").number_format = INT
    o.cell(i, 4, float(ads_by.get(rw.join_month, 0))).font = BLUE; o.cell(i, 4).number_format = RP
    o.cell(i, 5, f"=IF(B{i}=0,0,D{i}/B{i})").number_format = RP
o.cell(r2 + 2 + len(jm), 1, f"Cumulative starts from {base} followers who joined before 2025.").font = GREY

# ---------- Content ----------
from content import posts as content_posts, cost_per_follower, scorecard, follow_model, chat_lift, lift_pvalue, campaign_leads
ct = wb.create_sheet("Content", 4)
ct["A1"] = "Cost per follower, and which content wins followers vs chats (Jul 2025 - Nov 2026)"; ct["A1"].font = T
ct["A2"] = ("Boosted: single images use the data download (total reach at least 2x Instagram organic reach, or promotion metrics); other posts use reach of 5,000 or more. Rates use organic posts only. Rate ratio = follows vs a Self-worth/Reflect "
            "Carousel at the same reach (negative binomial model). Chat lift = IG leads on post day 0-2 vs expected; p from a "
            "permutation test. Source: analysis/content.py"); ct["A2"].font = GREY
header(ct, 4, ["Quarter", "Ad spend (Rp)", "Follows on boosted posts", "Follows on organic posts", "Kept followers (joined in quarter)",
               "Organic share of post follows", "Rp per boosted-post follow", "Rp per post follow (all)", "Rp per kept follower",
               "Kept followers not credited to a post"], [30, 14, 13, 13, 14, 13, 14, 14, 14, 14])
cq = cost_per_follower()
for i, (qt, rw) in enumerate(cq.iterrows(), 5):
    ct.cell(i, 1, str(qt))
    for j, v in enumerate([rw.spend, rw.follows_boosted, rw.follows_organic, rw.kept_followers], 2):
        c_ = ct.cell(i, j, float(v)); c_.font = BLUE; c_.number_format = RP if j == 2 else INT
cqe = 4 + len(cq)
first26 = 5 + [str(q_) for q_ in cq.index].index("2026Q1")
ct.cell(cqe + 1, 1, "2026 total").font = B
for j in range(2, 6):
    L_ = ct.cell(1, j).column_letter; ct.cell(cqe + 1, j, f"=SUM({L_}{first26}:{L_}{cqe})").number_format = RP if j == 2 else INT
for i in range(5, cqe + 2):
    ct.cell(i, 6, f"=IF(C{i}+D{i}=0,0,D{i}/(C{i}+D{i}))").number_format = PCT
    ct.cell(i, 7, f"=IF(C{i}=0,0,B{i}/C{i})").number_format = RP
    ct.cell(i, 8, f"=IF(C{i}+D{i}=0,0,B{i}/(C{i}+D{i}))").number_format = RP
    ct.cell(i, 9, f"=IF(E{i}=0,0,B{i}/E{i})").number_format = RP
    ct.cell(i, 10, f"=E{i}-C{i}-D{i}").number_format = INT
    if i == cqe + 1:
        for j in range(1, 11): ct.cell(i, j).font = B
ct.cell(cqe + 2, 1, ("Organic follows cost Rp0 in ads (content time not counted). 'Rp per boosted-post follow' charges all spend to "
                     "boosted posts: a ceiling, since boosted posts also get organic reach. Kept followers = still following on 24 Nov.")).font = GREY

d_ = content_posts(); model = follow_model(d_); lift = chat_lift(d_)
def block(r, by, title, labels_rr):
    ct.cell(r, 1, title).font = B
    header(ct, r + 1, [by.capitalize(), "Posts", "Boosted posts", "Organic reach", "Organic follows", "Organic saves + shares",
                       "Follows per 1k organic reach", "Saves + shares per 1k", "Follow rate ratio (model)", "Chat lift (day 0-2)", "Chat lift p"])
    sc = scorecard(d_, by).sort_values("follows_per_1k_organic", ascending=False)
    g = lift.groupby(by).agg(o=("obs", "sum"), e=("exp", "sum")); g["lift"] = g.o / g.e; g["p"] = lift_pvalue(lift, by)
    for i, (k, rw) in enumerate(sc.iterrows(), r + 2):
        ct.cell(i, 1, k)
        for j, v in enumerate([rw.posts, rw.boosted, rw.org_reach, rw.org_follows, rw.org_saves_shares], 2):
            c_ = ct.cell(i, j, float(v)); c_.font = BLUE; c_.number_format = INT
        ct.cell(i, 7, f"=IF(D{i}=0,0,E{i}/D{i}*1000)").number_format = "0.0"
        ct.cell(i, 8, f"=IF(D{i}=0,0,F{i}/D{i}*1000)").number_format = "0.0"
        rr = labels_rr.get(k, 1.0 if k in ("Self-worth & emotions", "Reflect / feel", "Carousel") else None)
        if rr is not None and rr > 0.001: ct.cell(i, 9, float(rr)).font = BLUE; ct.cell(i, 9).number_format = '0.00"x"'
        if k in g.index and g.e[k] > 0 and pd.notna(g.p[k]):
            ct.cell(i, 10, float(round(g.lift[k], 2))).font = BLUE; ct.cell(i, 10).number_format = '0.00"x"'
            ct.cell(i, 11, float(round(g.p[k], 2))).font = BLUE; ct.cell(i, 11).number_format = "0.00"
    return r + 2 + len(sc)
rr_of = lambda pre: {i.split(": ", 1)[1]: v for i, v in model.rate_ratio.items() if i.startswith(pre)}
r_ = block(cqe + 4, "topic", "By topic (keyword tagger seeded by a TF-IDF + NMF topic model)", rr_of("topic: "))
r_ = block(r_ + 1, "type", "By format", rr_of("type: "))
r_ = block(r_ + 1, "job", "By post job (what the post asks the reader to do)", rr_of("job: "))
ct.cell(r_, 1, (f"Boosted posts get {model.rate_ratio['boosted[T.True]']:.2f}x the follows of an organic post at the same reach "
                f"(95% CI {model.lo['boosted[T.True]']:.2f}-{model.hi['boosted[T.True]']:.2f}). Chat lift p above 0.1 = could be chance timing. "
                "Recruit and Hiring are the same posts, so their ratio is shared.")).font = GREY
r_ += 2
ct.cell(r_, 1, "Leads that carry a campaign label (65 of 180 leads in 2026)").font = B
header(ct, r_ + 1, ["Content behind the lead", "Campaign", "Leads", "Filled the form"])
for i, ((k, cmp), rw) in enumerate(campaign_leads().iterrows(), r_ + 2):
    ct.cell(i, 1, k); ct.cell(i, 2, cmp)
    ct.cell(i, 3, int(rw.leads)).font = BLUE; ct.cell(i, 4, int(rw.forms)).font = BLUE
from content import stories as _stories
S_ = _stories(); S_ = S_[S_.date >= "2026-01-01"]
r_ = i + 2
ct.cell(r_, 1, "Stories 2026 (data download)").font = B
header(ct, r_ + 1, ["Measure", "Value"])
for i2, (lab, v) in enumerate([("Stories posted", len(S_)), ("Accounts reached (sum)", int(S_.reach.sum())), ("Median reach per story", float(S_.reach.median())),
                               ("Replies (DMs)", int(S_.replies.sum())), ("Follows", int(S_.follows.sum())), ("Link taps", int(S_.link_taps.sum())),
                               ("Profile visits", int(S_.profile_visits.sum()))], r_ + 2):
    ct.cell(i2, 1, lab); ct.cell(i2, 2, v).font = BLUE; ct.cell(i2, 2).number_format = INT
ct.cell(i2 + 1, 1, "Days with a story had 1.45x the IG leads of days without (p 0.09, month-adjusted Poisson): a weak chat signal.").font = GREY
ct.freeze_panes = "B5"

# ---------- To_Fill ----------
tf = wb.create_sheet("To_Fill")
tf["A1"] = "Numbers to replace with real data"; tf["A1"].font = T
header(tf, 3, ["Item", "Why it matters", "Where"], [44, 70, 30])
todo = [("BI Sibolga invoice amount", "B2B revenue is 0 for January without it", "B2B_Engagements!F5"),
        ("Telering batch 1 invoice (Flash vs Deep split)", "Revenue now uses the Rp311k midpoint", "B2B_Engagements!F6"),
        ("Telering batch 2 invoice", "Same", "B2B_Engagements!F7"),
        ("Telering head count (25 vs 20 + 21)", "Changes sessions and revenue", "B2B_Engagements!D6:D7"),
        ("What happened in Apr-Jun 2025 (1,100 of today's followers joined then)", "29% of the base; tells us which kind of campaign builds lasting followers", "Organic_Growth"),
        ("Download the Instagram data every 90 days", "Gives follows, unfollows and the follower list for the next window", "Organic_Growth"),
        ("Ads Manager export by campaign objective", "Separates follower campaigns from chat campaigns, so cost per follow is real", "Monthly!B"),
        ("Target cost per follower and B2B sessions per month", "Targets are placeholders", "Inputs!C9:C10")]
for i, rw in enumerate(todo, 4):
    for j, v in enumerate(rw, 1): tf.cell(i, j, v).font = N
    tf.cell(i, 1).fill = YEL

for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
wb.save(OUT); print("saved", OUT)
