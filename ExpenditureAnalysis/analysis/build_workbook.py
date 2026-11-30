"""
Step 3: build TJ_Expenditure_Analysis.xlsx from output/lines_classified.csv.

Run from financial-estimations/:
    python3 ExpenditureAnalysis/analysis/extract.py "<path to Teman Journey.xlsx>"
    python3 ExpenditureAnalysis/analysis/classify.py
    python3 ExpenditureAnalysis/analysis/build_workbook.py
Then recalculate (LibreOffice recalc.py or open in Excel): openpyxl writes formulas without values.

Every summary number is a SUMIFS formula over the Lines sheet, so re-tagging a line in Lines updates everything.
"""
import csv, os, re, sys
from collections import OrderedDict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.comments import Comment

HERE = os.path.dirname(__file__)
sys.path.insert(0, HERE)
import reference as R               # hand-entered values (raw totals, known revenue, benchmarks)
ROOT = os.path.join(HERE, "..")
IN = os.path.join(ROOT, "output", "lines_classified.csv")
OUT = os.path.join(ROOT, "TJ_Expenditure_Analysis.xlsx")
V15 = os.path.join(ROOT, "..", "CompanyWideAnalysis", "TemanJourney_Model_2027_v15.xlsx")

import importlib.util
spec = importlib.util.spec_from_file_location("classify_rules", os.path.join(HERE, "classify.py"))
# read the taxonomy without re-running classify's main block
src = open(os.path.join(HERE, "classify.py")).read()
CAT = eval(re.search(r"CAT = (\{.*?\n\})", src, re.S).group(1))

lines = list(csv.DictReader(open(IN)))
for r in lines:
    r["amount_rp"] = int(r["amount_rp"])
    s = r["item"].lower()
    r["founder"] = ("Galih" if "galih" in s else "Riskia (Kia)") if r["payee_type"] == "Founder" else ""

MONTHS = ["2025-07", "2025-08", "2025-09", "2025-10", "2025-11", "2025-12",
          "2026-01", "2026-02", "2026-03", "2026-04", "2026-05", "2026-06", "2026-07",
          "2026-08", "2026-09", "2026-10", "2026-11"]
MLABEL = {m: ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"][int(m[5:]) - 1] + "-" + m[2:4] for m in MONTHS}
N2026 = 10  # months of 2026 with data (July has no tab)

# ------------------------------------------------------------------ styles
F = "Arial"
f_norm = Font(name=F, size=10)
f_bold = Font(name=F, size=10, bold=True)
f_head = Font(name=F, size=10, bold=True, color="FFFFFF")
f_title = Font(name=F, size=14, bold=True)
f_sub = Font(name=F, size=10, italic=True, color="555555")
f_blue = Font(name=F, size=10, color="0000FF")
f_green = Font(name=F, size=10, color="008000")
f_green_b = Font(name=F, size=10, color="008000", bold=True)
fill_head = PatternFill("solid", fgColor="2F4858")
fill_grp = PatternFill("solid", fgColor="E8EEF1")
fill_tot = PatternFill("solid", fgColor="D5E1E7")
fill_yel = PatternFill("solid", fgColor="FFFF00")
fill_flag = PatternFill("solid", fgColor="FCE4D6")
thin = Side(style="thin", color="BBBBBB")
b_top = Border(top=thin)
RP = '#,##0;(#,##0);"-"'
RPM = '#,##0.0;(#,##0.0);"-"'
PCT = '0.0%;(0.0%);"-"'
wrap = Alignment(wrap_text=True, vertical="top")

wb = openpyxl.Workbook()

def sheet(name, title, sub=None):
    ws = wb.create_sheet(name)
    ws["A1"] = title; ws["A1"].font = f_title
    if sub: ws["A2"] = sub; ws["A2"].font = f_sub
    ws.sheet_view.showGridLines = False
    return ws

def header(ws, row, labels, col=1):
    for i, h in enumerate(labels):
        c = ws.cell(row, col + i, h); c.font = f_head; c.fill = fill_head
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")

def style_range(ws, r0, r1, c0, c1, font=f_norm):
    for r in range(r0, r1 + 1):
        for c in range(c0, c1 + 1):
            if ws.cell(r, c).font != font and ws.cell(r, c).font in (None,): pass
            ws.cell(r, c).font = ws.cell(r, c).font if ws.cell(r, c).font.b or ws.cell(r, c).font.color and ws.cell(r, c).font.color.rgb not in (None, "FF000000") else font

# ------------------------------------------------------------------ Lines (the data)
wsL = wb.active; wsL.title = "Lines"
COLS = [("month", "Month", 9), ("year", "Year", 6), ("source_tab", "Source tab", 14), ("source_cell", "Source cell", 8),
        ("program", "Program / event", 34), ("client_type", "Client type", 16), ("item", "Item (as written)", 44),
        ("amount_rp", "Amount (Rp)", 13), ("category_code", "Code", 6), ("nature_group", "Nature group", 22),
        ("sub_category", "Sub-category", 36), ("function", "Function", 18), ("cost_behaviour", "Cost behaviour", 12),
        ("payee_type", "Payee type", 20), ("founder", "Founder", 12), ("fronted_by", "Paid first by (ditalang)", 14),
        ("model_line_v15", "v15 model line", 22), ("raw_note", "Note in raw file", 34), ("flags", "Review flags", 50)]
wsL["A1"] = "Lines: every expense line from the raw file, tagged"; wsL["A1"].font = f_title
wsL["A2"] = ("One row per amount in the itemised (left) list of each monthly tab. The payee transfer list on the right of each tab is "
             "ignored (same money, regrouped). Bank account numbers and counseling client names are removed. "
             "Change a Code here (and its Nature group / Sub-category) and every summary sheet updates.")
wsL["A2"].font = f_sub
HR = 4
header(wsL, HR, [c[1] for c in COLS])
lines.sort(key=lambda r: (r["month"], r["source_tab"], int(re.sub(r"\D", "", r["source_cell"])), r["source_cell"]))
for i, r in enumerate(lines):
    rr = HR + 1 + i
    for j, (k, _, _) in enumerate(COLS):
        c = wsL.cell(rr, j + 1, r[k]); c.font = f_norm
    wsL.cell(rr, 8).number_format = RP
    wsL.cell(rr, 8).font = f_blue
    if r["flags"]:
        wsL.cell(rr, 19).fill = fill_flag
for j, (_, _, w) in enumerate(COLS):
    wsL.column_dimensions[L(j + 1)].width = w
wsL.freeze_panes = "E5"
LAST = HR + len(lines)
wsL.auto_filter.ref = f"A{HR}:{L(len(COLS))}{LAST}"
TOT_ROW = LAST + 2
wsL.cell(TOT_ROW, 7, "Total of all lines").font = f_bold
wsL.cell(TOT_ROW, 8, f"=SUM(H{HR+1}:H{LAST})").number_format = RP
wsL.cell(TOT_ROW, 8).font = f_bold

def rng(col):  # absolute column range on Lines
    return f"Lines!${col}${HR+1}:${col}${LAST}"
R_AMT, R_MON, R_YEAR, R_PROG, R_CLI, R_CODE, R_GRP, R_FUNC, R_BEH, R_PAY, R_FOUND, R_FRONT, R_FLAG = (
    rng("H"), rng("A"), rng("B"), rng("E"), rng("F"), rng("I"), rng("J"), rng("L"), rng("M"), rng("N"), rng("O"), rng("P"), rng("S"))

# ------------------------------------------------------------------ By_Month
wsM = sheet("By_Month", "Spending by category and month (Rp million)",
            "SUMIFS over Lines. Jul-25 to Dec-25 = last half of 2025. 2026 has 10 months of data: there is no July 2026 tab in the raw file.")
wsM["A3"] = "Unit divisor"; wsM["A3"].font = f_norm
wsM["B3"] = 1_000_000; wsM["B3"].font = f_blue; wsM["B3"].number_format = "#,##0"
wsM["C3"] = "Rp per Rp million. Set to 1 to see full rupiah."; wsM["C3"].font = f_sub
DIV = "By_Month!$B$3"
MC0 = 3  # first month column
cols = ["Code", "Category"] + [MLABEL[m] + (" (no data)" if m == "2026-07" else "") for m in MONTHS] + \
       ["Jul-Dec 2025", "Jan-Nov 2026", "2026 avg / month", "2026 share"]
header(wsM, 5, cols)
wsM.row_dimensions[5].height = 30
ColH25 = MC0 + len(MONTHS); Col26 = ColH25 + 1; ColAvg = Col26 + 1; ColSh = ColAvg + 1
groups = OrderedDict()
for code, (g, sub, beh, model) in CAT.items():
    groups.setdefault(g, []).append((code, sub))
r = 6
grp_rows, sub_rows, code_row = [], [], {}
for g, subs in groups.items():
    gr = r
    wsM.cell(gr, 2, g).font = f_bold
    for c in range(1, ColSh + 1): wsM.cell(gr, c).fill = fill_grp
    r += 1
    first = r
    for code, sub in subs:
        wsM.cell(r, 1, code).font = f_norm
        wsM.cell(r, 2, sub).font = f_norm
        for k, m in enumerate(MONTHS):
            c = wsM.cell(r, MC0 + k, f'=SUMIFS({R_AMT},{R_CODE},$A{r},{R_MON},"{m}")/{DIV}')
            c.number_format = RPM; c.font = f_norm
        code_row[code] = r; sub_rows.append(r); r += 1
    last = r - 1
    for k in range(len(MONTHS)):
        col = L(MC0 + k)
        c = wsM.cell(gr, MC0 + k, f"=SUM({col}{first}:{col}{last})"); c.number_format = RPM; c.font = f_bold
    grp_rows.append((gr, first, last))
TR = r
wsM.cell(TR, 2, "TOTAL SPENDING").font = f_bold
for k in range(len(MONTHS)):
    col = L(MC0 + k)
    c = wsM.cell(TR, MC0 + k, "=" + "+".join(f"{col}{g[0]}" for g in grp_rows)); c.number_format = RPM; c.font = f_bold
for c in range(1, ColSh + 1):
    wsM.cell(TR, c).fill = fill_tot; wsM.cell(TR, c).border = b_top
# period columns
c25a, c25b = L(MC0), L(MC0 + 5)
c26a, c26b = L(MC0 + 6), L(MC0 + len(MONTHS) - 1)
for rr in [g[0] for g in grp_rows] + sub_rows + [TR]:
    bold = rr in [g[0] for g in grp_rows] or rr == TR
    wsM.cell(rr, ColH25, f"=SUM({c25a}{rr}:{c25b}{rr})")
    wsM.cell(rr, Col26, f"=SUM({c26a}{rr}:{c26b}{rr})")
    wsM.cell(rr, ColAvg, f"={L(Col26)}{rr}/$B${TR+2}")
    wsM.cell(rr, ColSh, f"=IF(${L(Col26)}${TR}=0,0,{L(Col26)}{rr}/${L(Col26)}${TR})")
    for cc in (ColH25, Col26, ColAvg):
        wsM.cell(rr, cc).number_format = RPM; wsM.cell(rr, cc).font = f_bold if bold else f_norm
    wsM.cell(rr, ColSh).number_format = PCT; wsM.cell(rr, ColSh).font = f_bold if bold else f_norm
wsM.cell(TR + 2, 1, "Months of 2026 with data").font = f_norm
wsM.cell(TR + 2, 2, N2026).font = f_blue
wsM.cell(TR + 2, 2).comment = Comment("Jan-Jun and Aug-Nov 2026. The raw file has no July 2026 tab. Change if July is added.", "CFO")
wsM.cell(TR + 3, 1, "Check: total equals Lines total").font = f_norm
c = wsM.cell(TR + 3, 2, f"=ROUND(SUM({L(MC0)}{TR}:{L(MC0+len(MONTHS)-1)}{TR})*{DIV}-Lines!H{TOT_ROW},0)")
c.number_format = RP; c.font = f_norm
wsM.cell(TR + 3, 3, "should be 0").font = f_sub
wsM.column_dimensions["A"].width = 13; wsM.column_dimensions["B"].width = 42
for k in range(MC0, ColSh + 1): wsM.column_dimensions[L(k)].width = 9.5
for cc in (ColH25, Col26, ColAvg): wsM.column_dimensions[L(cc)].width = 12
wsM.freeze_panes = "C6"
BM_TR, BM_COL26, BM_AVG = TR, L(Col26), L(ColAvg)

# behaviour / function blocks under the main table
r = TR + 6
wsM.cell(r, 2, "By cost behaviour").font = f_bold; header(wsM, r + 1, ["", "Behaviour"] + [MLABEL[m] for m in MONTHS] + ["Jul-Dec 2025", "Jan-Nov 2026", "2026 avg / month", "2026 share"])
beh_rows = {}
for i, b in enumerate(["Variable", "Fixed", "Discretionary", "One-off", "Unknown"]):
    rr = r + 2 + i; wsM.cell(rr, 2, b).font = f_norm; beh_rows[b] = rr
    for k, m in enumerate(MONTHS):
        c = wsM.cell(rr, MC0 + k, f'=SUMIFS({R_AMT},{R_BEH},$B{rr},{R_MON},"{m}")/{DIV}'); c.number_format = RPM; c.font = f_norm
    for cc, f in ((ColH25, f"=SUM({c25a}{rr}:{c25b}{rr})"), (Col26, f"=SUM({c26a}{rr}:{c26b}{rr})"),
                  (ColAvg, f"={L(Col26)}{rr}/$B${TR+2}"), (ColSh, f"=IF(${L(Col26)}${TR}=0,0,{L(Col26)}{rr}/${L(Col26)}${TR})")):
        c = wsM.cell(rr, cc, f); c.number_format = PCT if cc == ColSh else RPM; c.font = f_norm
r = r + 9
wsM.cell(r, 2, "By function").font = f_bold; header(wsM, r + 1, ["", "Function"] + [MLABEL[m] for m in MONTHS] + ["Jul-Dec 2025", "Jan-Nov 2026", "2026 avg / month", "2026 share"])
func_rows = {}
for i, fn in enumerate(["Delivery", "Leadership", "Sales & marketing", "Operations & admin", "Product & capability", "Unclear"]):
    rr = r + 2 + i; wsM.cell(rr, 2, fn).font = f_norm; func_rows[fn] = rr
    for k, m in enumerate(MONTHS):
        c = wsM.cell(rr, MC0 + k, f'=SUMIFS({R_AMT},{R_FUNC},$B{rr},{R_MON},"{m}")/{DIV}'); c.number_format = RPM; c.font = f_norm
    for cc, f in ((ColH25, f"=SUM({c25a}{rr}:{c25b}{rr})"), (Col26, f"=SUM({c26a}{rr}:{c26b}{rr})"),
                  (ColAvg, f"={L(Col26)}{rr}/$B${TR+2}"), (ColSh, f"=IF(${L(Col26)}${TR}=0,0,{L(Col26)}{rr}/${L(Col26)}${TR})")):
        c = wsM.cell(rr, cc, f); c.number_format = PCT if cc == ColSh else RPM; c.font = f_norm

# ------------------------------------------------------------------ By_Program
wsP = sheet("By_Program", "Direct cost per program or event (Rp million)",
            "Direct cost = codes D1-D8. 'Other' = non-delivery costs tagged to the event (e.g. Raker, brand events). "
            "Revenue is filled only where the raw file states it; yellow cells are for you to fill in.")
progs = OrderedDict()
for r_ in lines:
    if r_["program"] == "Company overhead": continue
    p = progs.setdefault(r_["program"], dict(client=r_["client_type"], first=r_["month"], last=r_["month"], amt=0))
    p["last"] = max(p["last"], r_["month"]); p["amt"] += r_["amount_rp"]
plist = sorted(progs.items(), key=lambda kv: -kv[1]["amt"])
dcodes = ["D1", "D2", "D3", "D4", "D5", "D6", "D7", "D8"]
hdr = ["Program / event", "Client type", "Months", "Lines"] + [CAT[c][1][:2] + " " + CAT[c][1][3:].split(",")[0].split("&")[0].strip() for c in dcodes] + \
      ["Direct cost", "Other cost", "Total", "of which paid to founders", "Revenue (Rp M, fill in)", "Contribution", "Contribution %", "Revenue / direct cost", "vs 3x rule"]
header(wsP, 4, hdr); wsP.row_dimensions[4].height = 42
wsP.cell(4, len(hdr)).comment = Comment("Teman Journey pricing rule: price at least 3x the variable cost. Below 3x = underpriced.", "CFO")
wsP["A3"] = "Pricing rule (price / direct cost at least)"; wsP["A3"].font = f_norm
wsP["B3"] = 3; wsP["B3"].font = f_blue; wsP["B3"].number_format = '0.0"x"'
KNOWN_REV = R.KNOWN_REV          # revenue we know, typed in reference.py
r = 5
for name, p in plist:
    wsP.cell(r, 1, name); wsP.cell(r, 2, p["client"])
    wsP.cell(r, 3, MLABEL[p["first"]] + ("" if p["first"] == p["last"] else " to " + MLABEL[p["last"]]))
    wsP.cell(r, 4, f'=COUNTIFS({R_PROG},$A{r})')
    for k, code in enumerate(dcodes):
        wsP.cell(r, 5 + k, f'=SUMIFS({R_AMT},{R_PROG},$A{r},{R_CODE},"{code}")/{DIV}')
    cD = 5 + len(dcodes)
    wsP.cell(r, cD, f"=SUM({L(5)}{r}:{L(cD-1)}{r})")
    wsP.cell(r, cD + 1, f'=SUMIFS({R_AMT},{R_PROG},$A{r})/{DIV}-{L(cD)}{r}')
    wsP.cell(r, cD + 2, f"={L(cD)}{r}+{L(cD+1)}{r}")
    wsP.cell(r, cD + 3, f'=SUMIFS({R_AMT},{R_PROG},$A{r},{R_PAY},"Founder")/{DIV}')
    rv = wsP.cell(r, cD + 4)
    if name in KNOWN_REV:
        rv.value = KNOWN_REV[name][0]; rv.font = f_blue; rv.comment = Comment(KNOWN_REV[name][1], "CFO")
    else:
        rv.fill = fill_yel
    wsP.cell(r, cD + 5, f'=IF({L(cD+4)}{r}="","",{L(cD+4)}{r}-{L(cD)}{r})')
    wsP.cell(r, cD + 6, f'=IF(OR({L(cD+4)}{r}="",{L(cD+4)}{r}=0),"",{L(cD+5)}{r}/{L(cD+4)}{r})')
    wsP.cell(r, cD + 7, f'=IF(OR({L(cD+4)}{r}="",{L(cD)}{r}=0),"",{L(cD+4)}{r}/{L(cD)}{r})')
    for c in range(1, cD + 8):
        cell = wsP.cell(r, c)
        if cell.font.color is None or cell.font.color.rgb in (None, "FF000000"): cell.font = f_norm
        if c >= 5: cell.number_format = RPM
    wsP.cell(r, cD + 6).number_format = PCT; wsP.cell(r, cD + 7).number_format = '0.0"x"'
    wsP.cell(r, cD + 8, f'=IF({L(cD+7)}{r}="","",IF({L(cD+7)}{r}>=$B$3,"OK","Below rule"))').font = f_norm
    wsP.cell(r, 4).number_format = "0"
    r += 1
PR_LAST = r - 1
wsP.cell(r, 1, "All programs").font = f_bold
for c in range(4, 5 + len(dcodes) + 4):
    cell = wsP.cell(r, c, f"=SUM({L(c)}5:{L(c)}{PR_LAST})"); cell.font = f_bold; cell.number_format = RPM if c > 4 else "0"; cell.fill = fill_tot
wsP.cell(r, 1).fill = fill_tot; wsP.cell(r, 2).fill = fill_tot; wsP.cell(r, 3).fill = fill_tot
PR_TOT = r
r += 3
wsP.cell(r, 1, "Direct cost by client type").font = f_bold
header(wsP, r + 1, ["Client type", "Jul-Dec 2025", "Jan-Nov 2026", "2026 share of direct cost"])
ctypes = sorted({p["client"] for _, p in plist} - {"Overhead"})
ct0 = r + 2
for i, ct in enumerate(ctypes):
    rr = ct0 + i
    wsP.cell(rr, 1, ct).font = f_norm
    wsP.cell(rr, 2, f'=(SUMIFS({R_AMT},{R_CLI},$A{rr},{R_YEAR},"2025",{R_GRP},"1. Direct delivery"))/{DIV}')
    wsP.cell(rr, 3, f'=(SUMIFS({R_AMT},{R_CLI},$A{rr},{R_YEAR},"2026",{R_GRP},"1. Direct delivery"))/{DIV}')
    for c in (2, 3): wsP.cell(rr, c).number_format = RPM; wsP.cell(rr, c).font = f_norm
ct1 = ct0 + len(ctypes) - 1
for i in range(len(ctypes)):
    rr = ct0 + i
    wsP.cell(rr, 4, f"=IF(SUM($C${ct0}:$C${ct1})=0,0,C{rr}/SUM($C${ct0}:$C${ct1}))").number_format = PCT
    wsP.cell(rr, 4).font = f_norm
wsP.column_dimensions["A"].width = 44; wsP.column_dimensions["B"].width = 22; wsP.column_dimensions["C"].width = 16
for c in range(4, 25): wsP.column_dimensions[L(c)].width = 11
wsP.freeze_panes = "B5"

# ------------------------------------------------------------------ People_and_Founders
wsF = sheet("People", "Who is paid, and how (Rp million)",
            "Payee type is set per line in Lines. Founder pay is split into salary and per-event fees so the true cost of founder time is visible.")
header(wsF, 4, ["Payee type", "Jul-Dec 2025", "Jan-Nov 2026", "2026 share"])
ptypes = ["Founder", "Staff", "Intern", "Freelance professional", "Intercompany (Coreitera)", "Vendor", "Other / unclear"]
for i, pt in enumerate(ptypes):
    rr = 5 + i
    wsF.cell(rr, 1, pt)
    wsF.cell(rr, 2, f'=SUMIFS({R_AMT},{R_PAY},$A{rr},{R_YEAR},"2025")/{DIV}')
    wsF.cell(rr, 3, f'=SUMIFS({R_AMT},{R_PAY},$A{rr},{R_YEAR},"2026")/{DIV}')
    wsF.cell(rr, 4, f"=IF(SUM($C$5:$C${4+len(ptypes)})=0,0,C{rr}/SUM($C$5:$C${4+len(ptypes)}))")
pe = 4 + len(ptypes)
wsF.cell(pe + 1, 1, "Total");
for c in (2, 3): wsF.cell(pe + 1, c, f"=SUM({L(c)}5:{L(c)}{pe})")
for rr in range(5, pe + 2):
    for c in range(1, 5):
        wsF.cell(rr, c).font = f_bold if rr == pe + 1 else f_norm
        if c in (2, 3): wsF.cell(rr, c).number_format = RPM
        if c == 4: wsF.cell(rr, c).number_format = PCT
r = pe + 4
wsF.cell(r, 1, "Founder pay in detail").font = f_bold
header(wsF, r + 1, ["Founder / component", "Jul-Dec 2025", "Jan-Nov 2026", "2026 avg / month"])
comp = [("Riskia (Kia): salary (P1)", "Riskia (Kia)", ["P1"]),
        ("Riskia (Kia): delivery fees (D1-D4)", "Riskia (Kia)", ["D1", "D2", "D3", "D4"]),
        ("Riskia (Kia): program travel (D6)", "Riskia (Kia)", ["D6"]),
        ("Galih: delivery fees (D1-D4)", "Galih", ["D1", "D2", "D3", "D4"]),
        ("Galih: program travel (D6)", "Galih", ["D6"])]
f0 = r + 2
for i, (lab, who, codes) in enumerate(comp):
    rr = f0 + i
    wsF.cell(rr, 1, lab)
    for c, yr in ((2, "2025"), (3, "2026")):
        wsF.cell(rr, c, "=(" + "+".join(f'SUMIFS({R_AMT},{R_FOUND},"{who}",{R_CODE},"{cd}",{R_YEAR},"{yr}")' for cd in codes) + f")/{DIV}")
    wsF.cell(rr, 4, f"=C{rr}/By_Month!$B${BM_TR+2}")
fe = f0 + len(comp) - 1
wsF.cell(fe + 1, 1, "All founder pay and founder travel")
for c in (2, 3, 4): wsF.cell(fe + 1, c, f"=SUM({L(c)}{f0}:{L(c)}{fe})")
wsF.cell(fe + 2, 1, "Fees as % of Riskia's salary (2026)")
wsF.cell(fe + 2, 3, f"=IF(C{f0}=0,0,C{f0+1}/C{f0})")
for rr in range(f0, fe + 3):
    for c in range(1, 5):
        wsF.cell(rr, c).font = f_bold if rr == fe + 1 else f_norm
        if c > 1: wsF.cell(rr, c).number_format = RPM
wsF.cell(fe + 2, 3).number_format = PCT
r = fe + 5
wsF.cell(r, 1, "Staff paid event fees on top of monthly pay").font = f_bold
header(wsF, r + 1, ["Measure", "Jul-Dec 2025", "Jan-Nov 2026"])
wsF.cell(r + 2, 1, "Staff delivery fees (D1-D4, payee = Staff)")
for c, yr in ((2, "2025"), (3, "2026")):
    wsF.cell(r + 2, c, "=(" + "+".join(f'SUMIFS({R_AMT},{R_PAY},"Staff",{R_CODE},"{cd}",{R_YEAR},"{yr}")' for cd in ["D1", "D2", "D3", "D4"]) + f")/{DIV}")
wsF.cell(r + 3, 1, "Staff monthly pay (P2)")
for c, yr in ((2, "2025"), (3, "2026")):
    wsF.cell(r + 3, c, f'=SUMIFS({R_AMT},{R_CODE},"P2",{R_YEAR},"{yr}")/{DIV}')
for rr in (r + 2, r + 3):
    for c in range(1, 4):
        wsF.cell(rr, c).font = f_norm
        if c > 1: wsF.cell(rr, c).number_format = RPM
wsF.column_dimensions["A"].width = 42
for c in "BCD": wsF.column_dimensions[c].width = 15
PEOPLE_F0, PEOPLE_FE = f0, fe

# ------------------------------------------------------------------ Fronted_and_Unpaid
wsD = sheet("Owed_to_People", "Money people paid first for the company (ditalang) - Rp million",
            "From the notes in the raw file ('ditalang X', 'belum dibayar'). These are likely debts to founders and staff "
            "unless they were already paid back. Confirm each one against the bank account.")
header(wsD, 4, ["Paid first by", "Jul-Dec 2025", "Jan-Nov 2026", "Lines"])
people = sorted({r_["fronted_by"] for r_ in lines if r_["fronted_by"]})
for i, pp in enumerate(people):
    rr = 5 + i
    wsD.cell(rr, 1, pp)
    wsD.cell(rr, 2, f'=SUMIFS({R_AMT},{R_FRONT},$A{rr},{R_YEAR},"2025")/{DIV}')
    wsD.cell(rr, 3, f'=SUMIFS({R_AMT},{R_FRONT},$A{rr},{R_YEAR},"2026")/{DIV}')
    wsD.cell(rr, 4, f'=COUNTIFS({R_FRONT},$A{rr})')
de = 4 + len(people)
wsD.cell(de + 1, 1, "Total paid first by people")
for c in (2, 3, 4): wsD.cell(de + 1, c, f"=SUM({L(c)}5:{L(c)}{de})")
wsD.cell(de + 2, 1, "Lines marked 'not yet paid' (belum dibayar)")
wsD.cell(de + 2, 3, f'=SUMIFS({R_AMT},{R_FLAG},"*Not yet paid*")/{DIV}')
wsD.cell(de + 2, 4, f'=COUNTIFS({R_FLAG},"*Not yet paid*")')
for rr in range(5, de + 3):
    for c in range(1, 5):
        wsD.cell(rr, c).font = f_bold if rr == de + 1 else f_norm
        if c in (2, 3): wsD.cell(rr, c).number_format = RPM
r = de + 5
wsD.cell(r, 1, "The lines").font = f_bold
header(wsD, r + 1, ["Month", "Item", "Amount (Rp)", "Paid first by", "Note in raw file"])
k = r + 2
for r_ in lines:
    if r_["fronted_by"] or "Not yet paid" in r_["flags"]:
        wsD.cell(k, 1, r_["month"]); wsD.cell(k, 2, r_["item"]); wsD.cell(k, 3, r_["amount_rp"]).number_format = RP
        wsD.cell(k, 4, r_["fronted_by"]); wsD.cell(k, 5, r_["raw_note"])
        for c in range(1, 6): wsD.cell(k, c).font = f_norm
        wsD.cell(k, 3).font = f_blue
        k += 1
wsD.column_dimensions["A"].width = 30; wsD.column_dimensions["B"].width = 46; wsD.column_dimensions["C"].width = 14
wsD.column_dimensions["D"].width = 14; wsD.column_dimensions["E"].width = 40
OWED_TOT = de + 1

# ------------------------------------------------------------------ Model_Bridge
v15 = openpyxl.load_workbook(V15, data_only=True)["Inputs"]
vrow = {v15.cell(i, 1).value: i for i in range(1, v15.max_row + 1)}
def vv(k): return v15.cell(vrow[k], 3).value
wsB = sheet("Model_Bridge", "2026 actuals vs the 2027 model (v15) - Rp million per month",
            "Actual = 2026 average per month with data (By_Month). Model = v15 Inputs values, copied here (blue) with their source cell. "
            "Use the gap column to decide which v15 inputs to update.")
header(wsB, 4, ["Cost line", "Actual 2026 avg / month", "v15 model / month", "Gap (actual - model)", "v15 source", "What it means"])
def avg(codes): return "+".join(f"By_Month!${BM_AVG}${code_row[c]}" for c in codes)
bridge = [
 ("Office: rent + utilities + supplies", avg(["O1", "O2", "O3"]), vv("o_office"), "Inputs!C%d (o_office)" % vrow["o_office"],
  "Model uses 5.0 rent; the raw file shows 2.0 rent, Feb-Jun 2026 only. Confirm rent from Jul 2026 (no lines Aug-Nov)."),
 ("Software + IG ads", avg(["S1", "M1"]), vv("o_saas"), "Inputs!C%d (o_saas)" % vrow["o_saas"],
  "Annual plans (Zoom, Canva, CapCut) are paid in one month; the average smooths them."),
 ("Staff pay + interns (base team)", avg(["P2", "P3"]),
  sum(vv(k) for k in ["o_lead_mkt", "o_socmed", "o_intern_mkt", "o_pic", "o_admin", "o_intern_ops"]),
  "Inputs!C%d:C%d (o_lead_mkt..o_intern_ops)" % (vrow["o_lead_mkt"], vrow["o_intern_ops"]),
  "Excludes event fees paid to staff (see People). Before BPJS + THR."),
 ("Founder salary", avg(["P1"]), vv("f_sal1") + vv("f_sal2"), "Inputs!C%d + C%d (f_sal1 + f_sal2)" % (vrow["f_sal1"], vrow["f_sal2"]),
  "2026: one founder at 10.0. The model's 25.0 is the 2027 plan for both founders."),
 ("Accountant / tax consultant", "0", vv("o_acct"), "Inputs!C%d (o_acct)" % vrow["o_acct"],
  "No accounting or tax line in the raw file. Either it is paid elsewhere or it is missing."),
 ("Team planning, training, strategy (T1-T3)", avg(["T1", "T2", "T3"]), 0, "not in model", "Not in the model; add a small budget line."),
 ("One-off assets and fit-out (A1)", avg(["A1"]), 0, "not in model", "One-off; keep out of the monthly run-rate, but budget a capex line."),
]
for i, (lab, act, mod, srcc, note) in enumerate(bridge):
    rr = 5 + i
    wsB.cell(rr, 1, lab).font = f_norm
    c = wsB.cell(rr, 2, "=" + act); c.font = f_green; c.number_format = RPM
    c = wsB.cell(rr, 3, mod); c.font = f_blue; c.number_format = RPM
    c = wsB.cell(rr, 4, f"=B{rr}-C{rr}"); c.font = f_norm; c.number_format = RPM
    wsB.cell(rr, 5, srcc).font = f_sub; wsB.cell(rr, 6, note).font = f_norm; wsB.cell(rr, 6).alignment = wrap
r = 5 + len(bridge) + 2
wsB.cell(r, 1, "Unit cost evidence for delivery inputs").font = f_bold
header(wsB, r + 1, ["Input", "Evidence in 2025-26 actuals", "v15 value", "", "v15 source", "Comment"])
ev = [
 ("Coreitera fee per participant (core_fee)", "70k (Bootcamp, 92 pax); 75k (BFI DISC, MHCU); 300k per package (Dec 2025)", vv("core_fee"),
  "Inputs!C%d" % vrow["core_fee"], "Matches 75k. The Dec 2025 300k 'package' rate is different: confirm what it included."),
 ("Lead facilitator fee per regional event day", "Mostly 3.0-4.0M per person per event (BI KPW Manado, Batam, Sibolga, Kaltara)", None, "-",
  "A 2-handler KPW event costs about 6-8M in fees alone, before travel. v15 c_kpw = 8M total, so travel must be paid by the client."),
 ("Travel per person per regional trip (travel_pp)", "Flights 1.1-1.3M one way (Solo 2025); Batam/Pekanbaru group flights 11.7M", vv("travel_pp"),
  "Inputs!C%d" % vrow["travel_pp"], "3.5M per person is in range for Sumatra / Sulawesi trips."),
 ("Psychologist share of a counseling session", "60-70% of the session price (65% offline, 70% online), 10% mentor share on some", None, "-",
  "v15 c_b2cc = 40% of price. The actual share is 60-70%. Update c_b2cc, or the B2C margin is overstated."),
 ("Project manager per project (pm_fee)", "3.0M per project (TDW 1, June program); Batam 3.0M + 1.0M bonus", vv("pm_fee"),
  "Inputs!C%d" % vrow["pm_fee"], "Actual PM pay is about 1.5x the model."),
]
for i, (a, b, c_, d, e) in enumerate(ev):
    rr = r + 2 + i
    wsB.cell(rr, 1, a).font = f_norm; wsB.cell(rr, 2, b).font = f_norm; wsB.cell(rr, 2).alignment = wrap
    if c_ is not None: wsB.cell(rr, 3, c_).font = f_blue; wsB.cell(rr, 3).number_format = "0.000"
    wsB.cell(rr, 5, d).font = f_sub; wsB.cell(rr, 6, e).font = f_norm; wsB.cell(rr, 6).alignment = wrap
    wsB.row_dimensions[rr].height = 42
wsB.column_dimensions["A"].width = 42; wsB.column_dimensions["B"].width = 40; wsB.column_dimensions["C"].width = 14
wsB.column_dimensions["D"].width = 14; wsB.column_dimensions["E"].width = 30; wsB.column_dimensions["F"].width = 60

# ------------------------------------------------------------------ Reconciliation
wsR = sheet("Reconciliation", "Our total vs the total written in each raw tab (Rp)",
            "Sheet total = the bottom-line SUM in the raw tab (blue, copied with its cell). Our total = SUMIFS over Lines.")
header(wsR, 4, ["Month", "Raw tab", "Raw total cell", "Raw tab total", "Our total", "Difference", "Why"])
REC = R.REC                       # raw tab totals, typed in reference.py
for i, (m, tab, cell, tot, why) in enumerate(REC):
    rr = 5 + i
    wsR.cell(rr, 1, MLABEL[m]); wsR.cell(rr, 2, tab); wsR.cell(rr, 3, cell)
    c = wsR.cell(rr, 4, tot); c.font = f_blue; c.number_format = RP
    c = wsR.cell(rr, 5, f'=SUMIFS({R_AMT},{R_MON},"{m}")'); c.number_format = RP
    c = wsR.cell(rr, 6, f"=E{rr}-D{rr}"); c.number_format = RP
    wsR.cell(rr, 7, why if why else "Matches to the rupiah.").alignment = wrap
    for cc in (1, 2, 3, 5, 6, 7): wsR.cell(rr, cc).font = f_norm
    if why: wsR.row_dimensions[rr].height = 30
re_ = 5 + len(REC)
wsR.cell(re_, 1, "Total").font = f_bold
for cc in (4, 5, 6):
    c = wsR.cell(re_, cc, f"=SUM({L(cc)}5:{L(cc)}{re_-1})"); c.font = f_bold; c.number_format = RP
wsR.cell(re_ + 2, 1, "Raw totals overstate Sep-Nov 2026 by").font = f_norm
c = wsR.cell(re_ + 2, 5, f"=-SUM(F{5+14}:F{5+16})"); c.number_format = RP; c.font = f_bold
for col, w in zip("ABCDEFG", (9, 16, 10, 15, 15, 14, 90)): wsR.column_dimensions[col].width = w
REC_OVER = f"Reconciliation!E{re_+2}"

# ------------------------------------------------------------------ Issues
wsI = sheet("Data_Issues", "Data issues and questions to confirm",
            "Ranked by money at stake. Owner suggestion in brackets. Answering these changes the numbers.")
header(wsI, 4, ["#", "Issue", "Rp at stake", "What to do"])
issues = [
 ("Sep-Nov 2026 raw tabs carry blocks copied from earlier months and add subtotals twice. Raw totals overstate spend by about 153M.",
  f"={REC_OVER}", "Stop copying last month's tab. Start each month from a clean template with one SUM at the bottom. [Admin]"),
 ("No July 2026 tab. A full month of spending is missing (likely 20-60M, including the 10M director salary and the Sibolga event).",
  None, "Rebuild July 2026 from bank statements. [Admin + Riskia]"),
 ("No office rent recorded after June 2026 (2.0M a month Feb-Jun).", None, "Confirm whether rent is still paid, and from which account. [Riskia]"),
 ("Many costs were paid first from personal accounts (ditalang Kia / Rina / Rana / Vania). The file does not show if they were paid back.",
  f"=Owed_to_People!C{OWED_TOT}*By_Month!$B$3", "Keep one reimbursement list with a 'paid back on' date. [Admin]"),
 ("No accounting, tax, BPJS or bank fee lines anywhere. Either paid elsewhere or not yet in place.", None,
  "Confirm. If missing, budget about 1.5M a month for an accountant (v15 o_acct). [Galih]"),
 ("Unlabelled amounts: 3,121,000 (Jul 2025 overhead) and 3,000,000 'Modal - LINK DRIVE' (Jan 2026).", "=6121000",
  "Say what these were; then re-tag in Lines. [Riskia]"),
 ("Program names to confirm: 'Otter' (Jul 2025), the June 2026 program (PM + 5 speakers + 6 co-facilitators), Bootcamp and Seminar Tuban clients, 'Roadmap Teman Journey' (Nov-Dec 2025).",
  None, "Name the client for each so it can be matched to revenue. [Riskia]"),
 ("April 2026: Ghaisa 336,000 appears twice (Konseling and Career Reading). May be one payment.", "=336000", "Check the bank transfer. [Admin]"),
 ("Revenue is not in this file, so we cannot compute margin per program. Only the Bootcamp value (91M) is written in the raw file.",
  None, "Add the invoice value per program in By_Program (yellow cells). [Galih]"),
]
for i, (a, b, c_) in enumerate(issues):
    rr = 5 + i
    wsI.cell(rr, 1, i + 1); wsI.cell(rr, 2, a); wsI.cell(rr, 4, c_)
    if b: wsI.cell(rr, 3, b).number_format = RP
    for cc in range(1, 5): wsI.cell(rr, cc).font = f_norm; wsI.cell(rr, cc).alignment = wrap
    wsI.row_dimensions[rr].height = 45
for col, w in zip("ABCD", (4, 80, 14, 60)): wsI.column_dimensions[col].width = w

# ------------------------------------------------------------------ Taxonomy
wsT = sheet("Taxonomy", "Expense categories (MECE) and how they map to the 2027 model",
            "Two axes: Nature (what the money buys) and Function (which part of the business it serves). "
            "Every line has exactly one code. Codes D* move with volume; P, S, O are the fixed base; M, T, A, G are choices.")
header(wsT, 4, ["Code", "Nature group", "Sub-category", "Cost behaviour", "v15 model line", "What goes here", "Examples from the raw file"])
DEF = {
 "D1": ("Fees to the lead trainer, speaker (narasumber) or facilitator of a paid program or event.", "BI KPW Manado Neneng 3.4M; TDW 1 speakers 3-4M"),
 "D2": ("Supporting people on an event: co-facilitators, field coordinators, documentation, project managers paid per project.", "Co-fasil 300-600k; Rizkita PM 3M"),
 "D3": ("Paid judging (penjurian), assessment reports, intake, rubrics, report review.", "Penjurian CBP Rupiah; Fit & Proper laporan asesmen 700k each"),
 "D4": ("Psychologist share of counseling sessions (B2C, EAP, Telering) and psychologist letters.", "60-70% of session price"),
 "D5": ("Assessments bought from Coreitera. Intercompany: cancels in a combined group view.", "Bootcamp 92 x 70k; MHCU 23 x 75k"),
 "D6": ("Flights, trains, hotels, meals and local transport for a program.", "Batam flights 11.7M; Solo flights"),
 "D7": ("ATK, booklets, name tags, event shirts, materials, banners made for one program.", "TDW booklet 1.1M"),
 "D8": ("Commission paid to whoever brought the deal.", "Putri 2.5% of Bootcamp margin"),
 "P1": ("Monthly salary of the founder / director.", "Riskia 10M a month"),
 "P2": ("Monthly pay of staff and retainers (marketing, operations, admin, design, video, research), plus bonus and allowances.", "Desya, Vania, Rana, Azka"),
 "P3": ("Intern allowances.", "Azka, Bilqisty, Reza 1M each (Jan-Mar 2026)"),
 "M1": ("Paid social ads.", "Meta / IG ads"),
 "M2": ("Brand events, media appearances, event tickets for networking.", "Halloween, Metro TV, Manager Fest"),
 "M3": ("Company shirts, banners and brand materials not tied to one program.", "Kaos Teman Journey"),
 "S1": ("Software subscriptions.", "Zoom, Canva, CapCut, Claude, Google Workspace"),
 "O1": ("Office rent.", "Sewa kantor 2M"),
 "O2": ("Electricity, wifi, phone credit.", "Listrik, wifi, pulsa"),
 "O3": ("Office meals and small supplies.", "Konsumsi"),
 "A1": ("Furniture, equipment and fit-out bought once.", "AC 3.85M, paving 5.26M, sofa 2.3M"),
 "T1": ("Team planning days (Raker): venue, food, shirts.", "Raker Dec 2025 venue 6.8M"),
 "T2": ("Training and capability for the team.", "Art therapy workshop 4.8M + travel"),
 "T3": ("Strategy and program development work by outside people.", "Roadmap Teman Journey (Karim, Ruri)"),
 "G1": ("Travel and daily allowances not tied to one program.", "Tiket dinas SG-JKT; uang jalan"),
 "U1": ("Lines with no clear label. Confirm and re-tag.", "Jul 2025 3.12M; Modal LINK DRIVE 3M"),
}
for i, (code, (g, sub, beh, model)) in enumerate(CAT.items()):
    rr = 5 + i
    for cc, v in enumerate([code, g, sub, beh, model, DEF[code][0], DEF[code][1]]):
        c = wsT.cell(rr, cc + 1, v); c.font = f_norm; c.alignment = wrap
    wsT.row_dimensions[rr].height = 30
r = 5 + len(CAT) + 2
wsT.cell(r, 1, "Function axis").font = f_bold
fdefs = [("Delivery", "Everything a paid program or session needs (all D codes)."),
         ("Leadership", "Founder pay."), ("Sales & marketing", "Ads, brand, marketing staff, design, video."),
         ("Operations & admin", "Admin and operations staff, office, software, assets, non-program travel."),
         ("Product & capability", "Team planning, training, research, strategy."), ("Unclear", "U1 lines.")]
for i, (a, b) in enumerate(fdefs):
    wsT.cell(r + 1 + i, 1, a).font = f_norm; wsT.cell(r + 1 + i, 2, b).font = f_norm
for col, w in zip("ABCDEFG", (16, 26, 40, 13, 24, 70, 44)): wsT.column_dimensions[col].width = w

# ------------------------------------------------------------------ Summary (first sheet)
wsS = wb.create_sheet("Summary", 0); wsS.sheet_view.showGridLines = False
wsS["A1"] = "Teman Journey expenditure, Jul 2025 - Nov 2026"; wsS["A1"].font = f_title
wsS["A2"] = ("Rp million. All numbers are formulas over the Lines sheet (green = link to another sheet). "
             "2026 has 10 months of data: there is no July 2026 tab."); wsS["A2"].font = f_sub
def link(cell, sheetref, fmt=RPM, bold=False):
    c = wsS[cell]; c.value = "=" + sheetref; c.font = f_green_b if bold else f_green; c.number_format = fmt
header(wsS, 4, ["Headline", "Value", "Note"])
heads = [
 ("Spending Jul-Dec 2025 (6 months)", f"By_Month!{L(ColH25)}{BM_TR}", RPM, "Matches the raw tabs to the rupiah."),
 ("Spending Jan-Nov 2026 (10 months with data)", f"By_Month!{BM_COL26}{BM_TR}", RPM, "Clean total, after removing copied blocks."),
 ("Average spending per month, 2026", f"By_Month!{BM_AVG}{BM_TR}", RPM, "Busy event months are 2-4x quiet months."),
 ("Fixed base per month, 2026 (people + software + office)", "+".join(f"By_Month!{BM_AVG}{code_row[c]}" for c in ["P1", "P2", "P3", "S1", "O1", "O2", "O3"]), RPM,
  "What the company spends with zero events."),
 ("Direct delivery share of 2026 spending", f"By_Month!{L(ColSh)}{grp_rows[0][0]}", PCT, "Fees, travel, materials for paid work."),
 ("Raw tabs overstate Sep-Nov 2026 by", f"{REC_OVER}/By_Month!$B$3", RPM, "Copied blocks and subtotals counted twice. See Reconciliation."),
 ("Founder pay and travel, 2026 (salary + event fees)", f"People!C{PEOPLE_FE+1}", RPM, "Fees on top of salary make founder time look cheaper than it is."),
 ("Paid first from personal accounts, 2026 (ditalang)", f"Owed_to_People!C{OWED_TOT}", RPM, "Possible debts to founders and staff. Confirm what was paid back."),
 ("Lines that need a decision or check", f'COUNTIF({R_FLAG},"?*")', "0", "Orange cells in Lines, column S."),
]
for i, (a, ref, fmt, note) in enumerate(heads):
    rr = 5 + i
    wsS.cell(rr, 1, a).font = f_norm
    link(f"B{rr}", ref, fmt, bold=True)
    wsS.cell(rr, 3, note).font = f_norm
r = 5 + len(heads) + 2
wsS.cell(r, 1, "Where the money went (by nature group)").font = f_bold
header(wsS, r + 1, ["Nature group", "Jul-Dec 2025", "Jan-Nov 2026", "2026 avg / month", "2026 share"])
for i, (gr, _, _) in enumerate(grp_rows):
    rr = r + 2 + i
    link(f"A{rr}", f"By_Month!B{gr}", "@")
    link(f"B{rr}", f"By_Month!{L(ColH25)}{gr}")
    link(f"C{rr}", f"By_Month!{BM_COL26}{gr}")
    link(f"D{rr}", f"By_Month!{BM_AVG}{gr}")
    link(f"E{rr}", f"By_Month!{L(ColSh)}{gr}", PCT)
rr = r + 2 + len(grp_rows)
wsS.cell(rr, 1, "Total").font = f_bold
link(f"B{rr}", f"By_Month!{L(ColH25)}{BM_TR}", bold=True); link(f"C{rr}", f"By_Month!{BM_COL26}{BM_TR}", bold=True)
link(f"D{rr}", f"By_Month!{BM_AVG}{BM_TR}", bold=True); link(f"E{rr}", f"By_Month!{L(ColSh)}{BM_TR}", PCT, bold=True)
r = rr + 3
wsS.cell(r, 1, "By cost behaviour").font = f_bold
header(wsS, r + 1, ["Behaviour", "Jul-Dec 2025", "Jan-Nov 2026", "2026 avg / month", "2026 share"])
for i, (b, br) in enumerate(beh_rows.items()):
    rr = r + 2 + i
    wsS.cell(rr, 1, b).font = f_norm
    link(f"B{rr}", f"By_Month!{L(ColH25)}{br}"); link(f"C{rr}", f"By_Month!{BM_COL26}{br}")
    link(f"D{rr}", f"By_Month!{BM_AVG}{br}"); link(f"E{rr}", f"By_Month!{L(ColSh)}{br}", PCT)
r = rr + 3
wsS.cell(r, 1, "Sheets in this file").font = f_bold
guide = [("By_Month", "Category x month table. The main view."), ("By_Program", "Direct cost per event; add revenue to get margin."),
         ("People", "Payee types; founder salary vs event fees."), ("Owed_to_People", "Costs paid first from personal accounts."),
         ("Model_Bridge", "2026 actuals vs v15 model inputs."), ("Reconciliation", "Our totals vs the raw tab totals, with reasons."),
         ("Data_Issues", "What to fix or confirm, ranked."), ("Taxonomy", "Category definitions."), ("Lines", "Every tagged line (the data).")]
for i, (a, b) in enumerate(guide):
    wsS.cell(r + 1 + i, 1, a).font = f_bold; wsS.cell(r + 1 + i, 2, b).font = f_norm
wsS.column_dimensions["A"].width = 52; wsS.column_dimensions["B"].width = 16; wsS.column_dimensions["C"].width = 16
wsS.column_dimensions["D"].width = 16; wsS.column_dimensions["E"].width = 12
for rr in range(5, 5 + len(heads)): wsS.cell(rr, 3).alignment = Alignment(wrap_text=False)

# general font pass on sheets for unset cells
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None and (c.font is None or c.font.name != F):
                c.font = Font(name=F, size=10, bold=c.font.b if c.font else False)

wb.save(OUT)
print("saved", OUT, "lines", len(lines))
