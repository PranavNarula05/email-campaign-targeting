r"""
Step 2 of 3: build the Excel workbook  ->  excel/email_campaign_targeting.xlsx

Every number on the analysis sheets is an Excel FORMULA (COUNTIFS, SUMIFS, AVERAGEIFS, SUMPRODUCT, VLOOKUP ...),
so the workbook recalculates by itself and anyone can click a cell to see how it was computed.
Only two kinds of typed-in numbers exist, and both are coloured blue:
  * the input assumptions on the Targeting sheet (cost per e-mail, gross margin, send size)
  * a few results copied from the Python notebook (out-of-sample checks Excel cannot run), each with a comment

Run AFTER the notebook (it reads outputs/hillstrom_clean.csv and outputs/*.csv), then run src/finish_in_excel.py
to add the PivotTables and let Excel calculate everything.

Run:  .venv\\Scripts\\python src\\build_workbook.py
"""
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.marker import DataPoint
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "outputs"
XLSX = ROOT / "excel" / "email_campaign_targeting.xlsx"

# ---------- styles ----------
FONT = "Arial"
BOLD = Font(name=FONT, bold=True)
TITLE = Font(name=FONT, bold=True, size=14)
NOTE = Font(name=FONT, italic=True, size=9, color="52514E")
BLUE = Font(name=FONT, color="0000FF")                       # typed-in input / copied value
HEAD_FILL = PatternFill("solid", fgColor="1F3864")
HEAD_FONT = Font(name=FONT, bold=True, color="FFFFFF")
INPUT_FILL = PatternFill("solid", fgColor="FFFF00")           # key assumptions the user may change
SUB_FILL = PatternFill("solid", fgColor="E8EEF7")
THIN = Side(style="thin", color="D6D5D0")
BOX = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
PCT1, PCT2 = "0.0%", "0.00%"
USD0, USD2 = '$#,##0;($#,##0);"-"', '$#,##0.00;($#,##0.00);"-"'
INT = "#,##0"

ARMS = ["No E-Mail", "Mens E-Mail", "Womens E-Mail"]
CONTROL = "No E-Mail"
N = 64000
LAST = N + 1                                                   # data rows 2..64001

df = pd.read_csv(OUT / "hillstrom_clean.csv")
assert len(df) == N


def header(ws, row, col, labels, widths=None):
    for j, lab in enumerate(labels):
        c = ws.cell(row=row, column=col + j, value=lab)
        c.font, c.fill, c.border = HEAD_FONT, HEAD_FILL, BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if widths:
        for j, w in enumerate(widths):
            ws.column_dimensions[get_column_letter(col + j)].width = w


def put(ws, ref, value, fmt=None, font=None, fill=None):
    c = ws[ref]
    c.value = value
    if fmt:
        c.number_format = fmt
    c.font = font or Font(name=FONT)
    if fill:
        c.fill = fill
    c.border = BOX
    return c


def style_chart(ch, title, y_title=None, y_fmt=None):
    ch.title = title
    ch.roundedCorners = False
    ch.legend.overlay = False
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    if y_title:
        ch.y_axis.title = y_title
    if y_fmt:
        ch.y_axis.numFmt = y_fmt
        ch.y_axis.number_format = y_fmt
    ch.y_axis.majorGridlines = None
    ch.height, ch.width = 7.5, 15


wb = Workbook()
wb._named_styles["Normal"].font = Font(name=FONT, size=10)    # Arial everywhere by default

# =====================================================================================
# Sheet: About
# =====================================================================================
ab = wb.active
ab.title = "About"
ab.column_dimensions["A"].width = 26
ab.column_dimensions["B"].width = 110
ab["A1"] = "E-mail Campaign Targeting: Hillstrom e-mail test (64,000 real customers)"
ab["A1"].font = TITLE
rows = [
    ("Business question", "Which customers should get which e-mail, and how much incremental revenue does targeting add vs sending one e-mail to everyone?"),
    ("Data", "Kevin Hillstrom, MineThatData E-Mail Analytics Challenge (2008): https://blog.minethatdata.com/2008/03/minethatdata-e-mail-analytics-and-data.html"),
    ("", "64,000 customers who bought in the last 12 months, randomly split into Mens E-Mail / Womens E-Mail / No E-Mail, tracked for 2 weeks. Real data, not simulated. Revenue in US$."),
    ("Uplift", "Uplift = result of an e-mailed group minus the No E-Mail group. Because the split was random, uplift is the effect CAUSED by the e-mail."),
    ("", ""),
    ("Sheet", "What it shows"),
    ("Campaign KPIs", "Visit rate (CTR proxy), conversion, AOV, revenue per customer and per 1,000 e-mails, incremental revenue, z-test and 95% CI per e-mail."),
    ("Segment Response", "Conversion and revenue per customer for every segment x e-mail, with uplift columns and colour scales."),
    ("Segment Uplift", "Revenue uplift per customer with a 95% confidence interval for every segment and the 6 targeting cells."),
    ("Targeting", "6 targeting cells, best e-mail per cell, break-even rule, strategy comparison and a cost sensitivity grid. Change the yellow inputs."),
    ("Pivots", "Excel PivotTables + slicers on the Data table for your own exploration."),
    ("Playbook", "Recommended action per targeting cell with the evidence behind it."),
    ("Data", "All 64,000 customers. Columns M-R are formulas (IF, VLOOKUP) that create the segment labels."),
    ("Lists", "Lookup table used by the VLOOKUP for past-year spend bands."),
    ("", ""),
    ("Colour code", "Blue text = typed-in value (an input or a result copied from the Python notebook). Black = formula. Yellow fill = assumption you should change."),
    ("Caution", "In-sample numbers flatter targeting. The notebook re-tests the targeting rule on held-out customers (500 random 50/50 splits); those results are shown in blue on Targeting."),
    ("Python notebook", "notebooks/email_campaign_targeting.ipynb (same data; every KPI here was checked against it)."),
]
for i, (a, b) in enumerate(rows, start=3):
    ab.cell(row=i, column=1, value=a).font = BOLD
    ab.cell(row=i, column=2, value=b).alignment = Alignment(wrap_text=True, vertical="top")
ab["A8"].font = ab["B8"].font = HEAD_FONT
ab["A8"].fill = ab["B8"].fill = HEAD_FILL

# =====================================================================================
# Sheet: Lists (lookup table for VLOOKUP with approximate match)
# =====================================================================================
ls = wb.create_sheet("Lists")
ls["A1"] = "Past-year spend bands (VLOOKUP approximate match: finds the largest 'From' <= the customer's spend)"
ls["A1"].font = BOLD
header(ls, 3, 1, ["From ($)", "Band label"], [12, 18])
BANDS = [(0, "$0 - $100"), (100, "$100 - $200"), (200, "$200 - $350"), (350, "$350 - $500"),
         (500, "$500 - $750"), (750, "$750 - $1,000"), (1000, "$1,000 +")]
for i, (lo, lab) in enumerate(BANDS, start=4):
    put(ls, f"A{i}", lo, USD0)
    put(ls, f"B{i}", lab)
wb.defined_names["spend_bands"] = DefinedName("spend_bands", attr_text="Lists!$A$4:$B$10")

# Check the VLOOKUP rule reproduces the original history_segment labels exactly (done in Python, before Excel)
py_band = pd.cut(df["history"], bins=[b for b, _ in BANDS] + [1e9], right=False, labels=[l for _, l in BANDS]).astype(str)
assert (py_band == df["spend_history"]).all(), "spend band boundaries do not match the raw data"

# =====================================================================================
# Sheet: Data  (raw columns + formula helper columns)
# =====================================================================================
ds = wb.create_sheet("Data")
cols = ["customer_id", "recency", "history", "mens", "womens", "zip_code", "newbie", "channel", "arm",
        "visit", "conversion", "spend",
        "recency_band", "spend_history", "past_category", "customer_type", "target_cell", "spend_sq"]
ds.append(cols)
raw = df[["customer_id", "recency", "history", "mens", "womens", "zip_code", "newbie", "channel", "arm",
          "visit", "conversion", "spend"]].itertuples(index=False)
for r, row in enumerate(raw, start=2):
    ds.append(list(row) + [
        f'=IF(B{r}<=3,"1-3 months",IF(B{r}<=6,"4-6 months",IF(B{r}<=9,"7-9 months","10-12 months")))',
        f"=VLOOKUP(C{r},spend_bands,2,TRUE)",
        f'=IF(AND(D{r}=1,E{r}=1),"Mens & Womens",IF(D{r}=1,"Mens only","Womens only"))',
        f'=IF(G{r}=1,"New","Existing")',
        f'=O{r}&" | "&P{r}',
        f"=L{r}^2",
    ])
tab = Table(displayName="tblData", ref=f"A1:R{LAST}")
tab.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
ds.add_table(tab)
ds.freeze_panes = "B2"
for j, w in enumerate([11, 8, 9, 6, 7, 10, 7, 12, 14, 6, 10, 8, 13, 14, 15, 13, 24, 10], start=1):
    ds.column_dimensions[get_column_letter(j)].width = w
for r in range(2, LAST + 1):
    ds[f"C{r}"].number_format = USD2
    ds[f"L{r}"].number_format = USD2

# Named ranges make formulas readable: =COUNTIFS(d_arm,"Mens E-Mail") instead of Data!$I$2:$I$64001
NAMES = {"d_recency": "B", "d_history": "C", "d_zip": "F", "d_channel": "H", "d_arm": "I", "d_visit": "J",
         "d_conversion": "K", "d_spend": "L", "d_recency_band": "M", "d_spend_history": "N",
         "d_past_category": "O", "d_customer_type": "P", "d_cell": "Q", "d_spend_sq": "R"}
for name, col in NAMES.items():
    wb.defined_names[name] = DefinedName(name, attr_text=f"Data!${col}$2:${col}${LAST}")

# =====================================================================================
# Sheet: Campaign KPIs
# =====================================================================================
kp = wb.create_sheet("Campaign KPIs", 1)
kp["A1"] = "Campaign KPIs by e-mail (2 weeks after the send)"
kp["A1"].font = TITLE
kp["A2"] = "All cells are formulas on the Data sheet. Columns C-D are compared with the No E-Mail control in column B."
kp["A2"].font = NOTE
header(kp, 4, 1, ["KPI"] + ARMS + ["How it is calculated"], [34, 15, 15, 15, 70])
kpi_rows = [
    ("Customers", "=COUNTIFS(d_arm,{c}$4)", INT, "COUNTIFS on the arm column"),
    ("Visitors", "=SUMIFS(d_visit,d_arm,{c}$4)", INT, "visit is 1/0, so SUMIFS counts visitors"),
    ("Buyers", "=SUMIFS(d_conversion,d_arm,{c}$4)", INT, "conversion is 1/0"),
    ("Revenue ($)", "=SUMIFS(d_spend,d_arm,{c}$4)", USD0, "total spend in 2 weeks"),
    ("Visit rate (CTR proxy)", "={c}6/{c}5", PCT2, "visitors / customers e-mailed"),
    ("Conversion rate (CVR)", "={c}7/{c}5", PCT2, "buyers / customers"),
    ("Visit-to-buy rate", "=IFERROR({c}7/{c}6,0)", PCT2, "buyers / visitors"),
    ("Average order value, AOV ($)", "=IFERROR({c}8/{c}7,0)", USD2, "revenue / buyers"),
    ("Revenue per customer ($)", "={c}8/{c}5", USD2, "revenue / customers"),
    ("Revenue per 1,000 e-mails ($)", "={c}13*1000", USD0, "the usual way to compare e-mail campaigns"),
    ("Incremental revenue per customer ($)", "={c}13-$B$13", USD2, "this arm minus No E-Mail = revenue CAUSED by the e-mail"),
    ("Incremental revenue in this test ($)", "={c}15*{c}5", USD0, "incremental per customer x customers e-mailed"),
    ("Revenue lift vs control", '=IF(COLUMN()=2,0,{c}13/$B$13-1)', PCT1, "relative lift"),
    ("Conversion uplift (percentage points)", "=({c}10-$B$10)*100", "0.00", "difference in CVR, in points"),
    ("z (two-proportion test, conversion)", '=IF(COLUMN()=2,0,({c}10-$B$10)/SQRT((({c}7+$B$7)/({c}5+$B$5))*(1-({c}7+$B$7)/({c}5+$B$5))*(1/{c}5+1/$B$5)))', "0.00", "pooled two-proportion z-test"),
    ("p-value (two-sided)", '=IF(COLUMN()=2,1,2*(1-NORMSDIST(ABS({c}19))))', "0.0E+00", "p < 0.05 -> unlikely to be chance"),
    ("Variance of spend per customer", "=(SUMIFS(d_spend_sq,d_arm,{c}$4)-{c}5*{c}13^2)/({c}5-1)", "0.00", "sample variance from sum of squares: (sum x^2 - n*mean^2)/(n-1)"),
    ("Revenue uplift 95% CI, low ($)", "={c}15-NORMSINV(0.975)*SQRT({c}21/{c}5+$B$21/$B$5)", USD2, "uplift - 1.96 x standard error"),
    ("Revenue uplift 95% CI, high ($)", "={c}15+NORMSINV(0.975)*SQRT({c}21/{c}5+$B$21/$B$5)", USD2, "uplift + 1.96 x standard error"),
]
for i, (lab, f, fmt, how) in enumerate(kpi_rows, start=5):
    put(kp, f"A{i}", lab, font=BOLD)
    for col in "BCD":
        put(kp, f"{col}{i}", f.format(c=col), fmt)
    put(kp, f"E{i}", how, font=NOTE)
kp.freeze_panes = "B5"

nb_kpis = pd.read_csv(OUT / "kpis_by_arm.csv", index_col=0)
for row, title, fmt, col in [(10, "Conversion rate by e-mail", "0.0%", "conversion_rate"),
                             (13, "Revenue per customer ($) by e-mail", "$0.00", "revenue_per_customer")]:
    ch = BarChart()
    ch.type = "col"
    ch.add_data(Reference(kp, min_col=2, max_col=4, min_row=row, max_row=row), from_rows=True, titles_from_data=False)
    ch.set_categories(Reference(kp, min_col=2, max_col=4, min_row=4, max_row=4))
    style_chart(ch, title, y_fmt=fmt)
    ch.y_axis.scaling.min = 0
    ch.y_axis.scaling.max = round(float(nb_kpis[col].max()) * 1.3, 4)   # head-room so labels don't hit the title
    ch.legend = None
    ch.varyColors = False
    s = ch.series[0]
    s.graphicalProperties.line.noFill = True
    # one colour per e-mail, same as the notebook charts: grey = no e-mail, blue = Mens, orange = Womens
    for idx, color in enumerate(["B9B8B3", "2A78D6", "EB6834"]):
        pt = DataPoint(idx=idx)
        pt.graphicalProperties.solidFill = color
        pt.graphicalProperties.line.noFill = True
        s.dPt.append(pt)
    s.dLbls = DataLabelList(showVal=True, showSerName=False, showCatName=False, showLegendKey=False)
    kp.add_chart(ch, "G4" if row == 10 else "G20")

# =====================================================================================
# Sheet: Segment Response
# =====================================================================================
DIMS = [
    ("Months since last purchase", "d_recency_band", ["1-3 months", "4-6 months", "7-9 months", "10-12 months"]),
    ("Past-year spend", "d_spend_history", [l for _, l in BANDS]),
    ("Purchase channel", "d_channel", ["Phone", "Web", "Multichannel"]),
    ("New vs existing customer", "d_customer_type", ["New", "Existing"]),
    ("Area", "d_zip", ["Urban", "Suburban", "Rural"]),
    ("Past purchase category", "d_past_category", ["Mens only", "Womens only", "Mens & Womens"]),
]
CELLS = [f"{p} | {t}" for p in ["Mens only", "Womens only", "Mens & Womens"] for t in ["New", "Existing"]]

sr = wb.create_sheet("Segment Response", 2)
sr["A1"] = "Response by segment and e-mail"
sr["A1"].font = TITLE
sr["A2"] = ("Customers, conversion rate and revenue per customer for each segment x e-mail (COUNTIFS / SUMIFS). "
            "Uplift = e-mail minus No E-Mail. Green = bigger uplift.")
sr["A2"].font = NOTE
labels = ["Segment", "Customers\nNo E-Mail", "Customers\nMens", "Customers\nWomens",
          "CVR\nNo E-Mail", "CVR\nMens", "CVR\nWomens", "Rev/cust\nNo E-Mail", "Rev/cust\nMens", "Rev/cust\nWomens",
          "CVR uplift Mens\n(pts)", "CVR uplift Womens\n(pts)", "Rev uplift Mens\n($/cust)", "Rev uplift Womens\n($/cust)"]
r = 4
chart_anchor_rows = {}
for title, name, levels in DIMS:
    sr.cell(row=r, column=1, value=title).font = Font(name=FONT, bold=True, size=11)
    r += 1
    header(sr, r, 1, labels)
    sr.row_dimensions[r].height = 44
    first = r + 1
    for lv in levels:
        r += 1
        put(sr, f"A{r}", lv, font=BOLD)
        for j, arm in enumerate(ARMS):
            n_col, cvr_col, rev_col = "BCD"[j], "EFG"[j], "HIJ"[j]
            put(sr, f"{n_col}{r}", f'=COUNTIFS({name},$A{r},d_arm,"{arm}")', INT)
            put(sr, f"{cvr_col}{r}", f'=SUMIFS(d_conversion,{name},$A{r},d_arm,"{arm}")/{n_col}{r}', PCT2)
            put(sr, f"{rev_col}{r}", f'=SUMIFS(d_spend,{name},$A{r},d_arm,"{arm}")/{n_col}{r}', USD2)
        put(sr, f"K{r}", f"=(F{r}-E{r})*100", "0.00")
        put(sr, f"L{r}", f"=(G{r}-E{r})*100", "0.00")
        put(sr, f"M{r}", f"=I{r}-H{r}", USD2)
        put(sr, f"N{r}", f"=J{r}-H{r}", USD2)
    chart_anchor_rows[title] = (first, r)
    r += 2
for col, w in zip("ABCDEFGHIJKLMN", [16, 11, 11, 11, 10, 10, 10, 11, 11, 11, 14, 14, 14, 14]):
    sr.column_dimensions[col].width = w
# One colour scale across all uplift cells (white = low, green = high)
sr.conditional_formatting.add(f"K6:L{r}", ColorScaleRule(start_type="min", start_color="FFFFFF", end_type="max", end_color="63BE7B"))
sr.conditional_formatting.add(f"M6:N{r}", ColorScaleRule(start_type="min", start_color="FFFFFF", end_type="max", end_color="63BE7B"))

first, last = chart_anchor_rows["Past purchase category"]
ch = BarChart()
ch.type = "col"
ch.add_data(Reference(sr, min_col=5, max_col=7, min_row=first - 1, max_row=last), titles_from_data=True)
ch.set_categories(Reference(sr, min_col=1, min_row=first, max_row=last))
style_chart(ch, "Conversion rate by past purchase category", y_fmt="0.0%")
for s, color in zip(ch.series, ["B9B8B3", "2A78D6", "EB6834"]):
    s.graphicalProperties.solidFill = color
    s.graphicalProperties.line.noFill = True
sr.add_chart(ch, "P4")
first, last = chart_anchor_rows["New vs existing customer"]
ch = BarChart()
ch.type = "col"
ch.add_data(Reference(sr, min_col=8, max_col=10, min_row=first - 1, max_row=last), titles_from_data=True)
ch.set_categories(Reference(sr, min_col=1, min_row=first, max_row=last))
style_chart(ch, "Revenue per customer: new vs existing customers", y_fmt="$0.00")
for s, color in zip(ch.series, ["B9B8B3", "2A78D6", "EB6834"]):
    s.graphicalProperties.solidFill = color
    s.graphicalProperties.line.noFill = True
sr.add_chart(ch, "P21")

# =====================================================================================
# Sheet: Segment Uplift (95% CI per segment, per e-mail)
# =====================================================================================
su = wb.create_sheet("Segment Uplift", 3)
su["A1"] = "Revenue uplift per customer with 95% confidence intervals"
su["A1"].font = TITLE
su["A2"] = ("Uplift = mean spend (e-mail) - mean spend (No E-Mail). SE = SQRT(var_T/n_T + var_C/n_C). "
            "CI = uplift +/- 1.96 x SE (NORMSINV(0.975)). 'Yes' = the CI excludes 0. With ~50 tests, a few 'Yes' can be luck: "
            "the notebook applies a Benjamini-Hochberg correction.")
su["A2"].font = NOTE
header(su, 4, 1, ["Dimension", "Segment", "E-mail", "n e-mailed", "n control", "Mean spend\ne-mailed", "Mean spend\ncontrol",
                  "Var\ne-mailed", "Var\ncontrol", "Uplift\n($/cust)", "SE", "95% CI\nlow", "95% CI\nhigh", "Significant\n(CI excludes 0)"],
       [26, 24, 15, 11, 10, 11, 11, 10, 10, 11, 9, 10, 10, 15])
su.row_dimensions[4].height = 44
r = 5
cell_rows = {}
for title, name, levels in DIMS + [("Targeting cell", "d_cell", CELLS)]:
    for lv in levels:
        for arm in ["Mens E-Mail", "Womens E-Mail"]:
            put(su, f"A{r}", title)
            put(su, f"B{r}", lv, font=BOLD)
            put(su, f"C{r}", arm)
            put(su, f"D{r}", f"=COUNTIFS({name},B{r},d_arm,C{r})", INT)
            put(su, f"E{r}", f'=COUNTIFS({name},B{r},d_arm,"{CONTROL}")', INT)
            put(su, f"F{r}", f"=SUMIFS(d_spend,{name},B{r},d_arm,C{r})/D{r}", USD2)
            put(su, f"G{r}", f'=SUMIFS(d_spend,{name},B{r},d_arm,"{CONTROL}")/E{r}', USD2)
            put(su, f"H{r}", f"=(SUMIFS(d_spend_sq,{name},B{r},d_arm,C{r})-D{r}*F{r}^2)/(D{r}-1)", "0.0")
            put(su, f"I{r}", f'=(SUMIFS(d_spend_sq,{name},B{r},d_arm,"{CONTROL}")-E{r}*G{r}^2)/(E{r}-1)', "0.0")
            put(su, f"J{r}", f"=F{r}-G{r}", USD2)
            put(su, f"K{r}", f"=SQRT(H{r}/D{r}+I{r}/E{r})", "0.000")
            put(su, f"L{r}", f"=J{r}-NORMSINV(0.975)*K{r}", USD2)
            put(su, f"M{r}", f"=J{r}+NORMSINV(0.975)*K{r}", USD2)
            put(su, f"N{r}", f'=IF(OR(L{r}>0,M{r}<0),"Yes","No")')
            if title == "Targeting cell":
                cell_rows[(lv, arm)] = r
            r += 1
su_last = r - 1
su.conditional_formatting.add(f"N5:N{su_last}", CellIsRule(operator="equal", formula=['"Yes"'], fill=PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")))
su.conditional_formatting.add(f"J5:J{su_last}", ColorScaleRule(start_type="num", start_value=-1, start_color="F8696B",
                                                              mid_type="num", mid_value=0, mid_color="FFFFFF",
                                                              end_type="num", end_value=2, end_color="63BE7B"))
su.freeze_panes = "D5"
su.auto_filter.ref = f"A4:N{su_last}"

# =====================================================================================
# Sheet: Targeting
# =====================================================================================
tg = wb.create_sheet("Targeting", 4)
nb_cells = pd.read_csv(OUT / "targeting_cells.csv", index_col=0)
nb_picks = pd.read_csv(OUT / "cell_pick_stability.csv", index_col=0)
nb_oos = pd.read_csv(OUT / "strategy_out_of_sample.csv", index_col=0)

tg["A1"] = "Targeting: which e-mail for which cell, and is it worth sending?"
tg["A1"].font = TITLE
tg["A2"] = "Change the yellow cells. Everything else recalculates. Cells = past purchase category x new/existing customer."
tg["A2"].font = NOTE
put(tg, "A4", "Cost per e-mail sent ($)", font=BOLD)
put(tg, "B4", 0.05, USD2, BLUE, INPUT_FILL)
tg["B4"].comment = Comment("ILLUSTRATIVE ASSUMPTION, not from the dataset. Include platform fees and the cost of list "
                           "fatigue/unsubscribes. Replace with your own number.", "analysis")
put(tg, "A5", "Gross margin on revenue (%)", font=BOLD)
put(tg, "B5", 0.40, "0%", BLUE, INPUT_FILL)
tg["B5"].comment = Comment("ILLUSTRATIVE ASSUMPTION, not from the dataset. Share of revenue left after product cost.", "analysis")
put(tg, "A6", "Customers in the next send", font=BOLD)
put(tg, "B6", 100000, INT, BLUE, INPUT_FILL)
tg["B6"].comment = Comment("Planning input. Results are scaled from this test (per customer) to this send size.", "analysis")
put(tg, "A7", "Break-even uplift per e-mail ($)", font=BOLD)
put(tg, "B7", "=B4/B5", USD2)
tg["C7"] = "An e-mail pays for itself only if revenue uplift x margin > cost, i.e. uplift > cost / margin."
tg["C7"].font = NOTE
for col, w in zip("ABCDEFGHIJKLMNOP", [36, 15, 14, 12, 11, 12, 12, 12, 12, 12, 15, 12, 10, 13, 14, 14]):
    tg.column_dimensions[col].width = w

header(tg, 9, 1, ["Targeting cell", "Past category", "Customer type", "Customers", "Share of list",
                  "Rev/cust\nNo E-Mail", "Rev/cust\nMens", "Rev/cust\nWomens", "Uplift\nMens", "Uplift\nWomens",
                  "Best e-mail\n(in-sample)", "Best uplift\n($/cust)", "Decision", "Uplift if sent\n($/cust)",
                  "Out-of-sample:\nsame pick %", "Out-of-sample:\nskip %"])
tg.row_dimensions[9].height = 42
for i, cell in enumerate(CELLS, start=10):
    past, ctype = cell.split(" | ")
    put(tg, f"A{i}", cell, font=BOLD)
    put(tg, f"B{i}", past)
    put(tg, f"C{i}", ctype)
    put(tg, f"D{i}", f"=COUNTIFS(d_cell,A{i})", INT)
    put(tg, f"E{i}", f"=D{i}/SUM($D$10:$D$15)", PCT1)
    put(tg, f"F{i}", f'=AVERAGEIFS(d_spend,d_cell,A{i},d_arm,"No E-Mail")', USD2)
    put(tg, f"G{i}", f'=AVERAGEIFS(d_spend,d_cell,A{i},d_arm,"Mens E-Mail")', USD2)
    put(tg, f"H{i}", f'=AVERAGEIFS(d_spend,d_cell,A{i},d_arm,"Womens E-Mail")', USD2)
    put(tg, f"I{i}", f"=G{i}-F{i}", USD2)
    put(tg, f"J{i}", f"=H{i}-F{i}", USD2)
    put(tg, f"K{i}", f'=IF(MAX(I{i},J{i})<=0,"No e-mail",IF(I{i}>=J{i},"Mens E-Mail","Womens E-Mail"))')
    put(tg, f"L{i}", f"=MAX(I{i},J{i},0)", USD2)
    put(tg, f"M{i}", f'=IF(L{i}>$B$7,"Send","Skip")')
    put(tg, f"N{i}", f'=IF(M{i}="Send",L{i},0)', USD2)
    best = nb_cells.loc[cell, "best_email_in_sample"]
    put(tg, f"O{i}", float(nb_picks.loc[cell, best]), "0%", BLUE)
    put(tg, f"P{i}", float(nb_picks.loc[cell, "No e-mail (uplift <= 0)"]), "0%", BLUE)
tg["O9"].comment = Comment("From the Python notebook (section 5): share of 500 random 50/50 splits in which half A "
                           "picked the same best e-mail for this cell. Low % = the pick is unstable (noise).", "analysis")
tg["P9"].comment = Comment("From the Python notebook: share of splits where neither e-mail had a positive uplift "
                           "in this cell on half A.", "analysis")
put(tg, "A16", "Total", font=BOLD)
put(tg, "D16", "=SUM(D10:D15)", INT, BOLD)
put(tg, "E16", "=SUM(E10:E15)", PCT1, BOLD)
tg.conditional_formatting.add("M10:M15", CellIsRule(operator="equal", formula=['"Skip"'], fill=PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")))
tg.conditional_formatting.add("I10:J15", ColorScaleRule(start_type="num", start_value=-0.5, start_color="F8696B",
                                                        mid_type="num", mid_value=0, mid_color="FFFFFF",
                                                        end_type="num", end_value=2.5, end_color="63BE7B"))

# Strategy comparison
tg["A18"] = "Strategy comparison (in-sample, all 64,000 customers) and value for the next send"
tg["A18"].font = Font(name=FONT, bold=True, size=11)
header(tg, 19, 1, ["Strategy", "Incremental\nrevenue per\n1,000 cust ($)", "Share of list\ne-mailed",
                   "Incremental revenue,\nnext send ($)", "E-mail cost,\nnext send ($)", "Gross profit after\ne-mail cost ($)",
                   "Out-of-sample\nper 1,000 ($)\n(notebook)", "Out-of-sample\n95% range low", "Out-of-sample\n95% range high"])
tg.row_dimensions[19].height = 56
strategies = [
    ("No e-mail", "=0", "=0", None),
    ("Mens e-mail to all", "=SUMPRODUCT($E$10:$E$15,$I$10:$I$15)*1000", "=1", "Mens e-mail to all"),
    ("Womens e-mail to all", "=SUMPRODUCT($E$10:$E$15,$J$10:$J$15)*1000", "=1", "Womens e-mail to all"),
    ("Random 50/50 Mens/Womens (as tested)", "=(B21+B22)/2", "=1", "Random 50/50 Mens/Womens (as in the test)"),
    ("Best e-mail per cell", '=SUMPRODUCT($E$10:$E$15,$L$10:$L$15)*1000', '=SUMIF($K$10:$K$15,"<>No e-mail",$E$10:$E$15)', "Targeted (best e-mail per cell)"),
    ("Best e-mail per cell, skip below break-even", "=SUMPRODUCT($E$10:$E$15,$N$10:$N$15)*1000", '=SUMIF($M$10:$M$15,"Send",$E$10:$E$15)', None),
]
for i, (name, f_rev, f_share, oos_key) in enumerate(strategies, start=20):
    put(tg, f"A{i}", name, font=BOLD)
    put(tg, f"B{i}", f_rev, USD0)
    put(tg, f"C{i}", f_share, "0%")
    put(tg, f"D{i}", f"=B{i}/1000*$B$6", USD0)
    put(tg, f"E{i}", f"=C{i}*$B$6*$B$4", USD0)
    put(tg, f"F{i}", f"=D{i}*$B$5-E{i}", USD0)
    if oos_key:
        put(tg, f"G{i}", round(float(nb_oos.loc[oos_key, "mean_per_1000"]), 2), USD0, BLUE)
        put(tg, f"H{i}", round(float(nb_oos.loc[oos_key, "p2.5"]), 2), USD0, BLUE)
        put(tg, f"I{i}", round(float(nb_oos.loc[oos_key, "p97.5"]), 2), USD0, BLUE)
    else:
        for c in "GHI":
            put(tg, f"{c}{i}", "n/a" if i == 25 else 0, USD0 if i != 25 else None, BLUE)
tg["G19"].comment = Comment("From the Python notebook (section 5): the e-mail is chosen per cell on a random half of "
                            "customers and measured on the other half, repeated 500 times. This is the honest estimate; "
                            "the in-sample column B flatters the targeted strategies.", "analysis")
tg["A26"] = ("Read: in-sample, 'best e-mail per cell' looks best, but out-of-sample it earns less than 'Mens e-mail to all' "
             "(the in-sample gain is mostly noise from small cells).")
tg["A26"].font = NOTE

ch = BarChart()
ch.type = "bar"
ch.add_data(Reference(tg, min_col=6, min_row=19, max_row=25), titles_from_data=True)
ch.set_categories(Reference(tg, min_col=1, min_row=20, max_row=25))
style_chart(ch, "Gross profit after e-mail cost, next send ($)", y_fmt="$#,##0")
ch.legend = None
ch.series[0].graphicalProperties.solidFill = "2A78D6"
ch.series[0].graphicalProperties.line.noFill = True
ch.y_axis.scaling.orientation = "minMax"
ch.x_axis.scaling.orientation = "maxMin"     # first strategy at the top
ch.y_axis.crosses = "max"                    # keep the $ axis at the bottom when categories are reversed
ch.width = 18
tg.add_chart(ch, "K18")

# Sensitivity grid: how does the answer change with the cost per e-mail?
tg["A29"] = "Sensitivity: gross profit per 1,000 customers after e-mail cost, by cost per e-mail (uses the margin in B5)"
tg["A29"].font = Font(name=FONT, bold=True, size=11)
header(tg, 30, 1, ["Cost per e-mail ($)", "Mens e-mail\nto all", "Best e-mail per cell,\nskip below break-even",
                   "Difference", "Share e-mailed\n(skip rule)"])
tg.row_dimensions[30].height = 42
for i, cost in enumerate([0.01, 0.05, 0.10, 0.25, 0.50, 1.00], start=31):
    put(tg, f"A{i}", cost, USD2, BLUE)
    put(tg, f"B{i}", f"=1000*($B$5*SUMPRODUCT($E$10:$E$15,$I$10:$I$15)-A{i})", USD0)
    put(tg, f"C{i}", f"=1000*SUMPRODUCT($E$10:$E$15,--($L$10:$L$15*$B$5>A{i}),$L$10:$L$15*$B$5-A{i})", USD0)
    put(tg, f"D{i}", f"=C{i}-B{i}", USD0)
    put(tg, f"E{i}", f"=SUMPRODUCT($E$10:$E$15,--($L$10:$L$15*$B$5>A{i}))", "0%")
tg["A37"] = ("Read: when e-mails are cheap, sending the Men's e-mail to everyone is as good as targeting. Skipping weak "
             "cells only pays once the all-in cost per e-mail approaches margin x uplift of those cells.")
tg["A37"].font = NOTE

# =====================================================================================
# Sheet: Playbook
# =====================================================================================
pb = wb.create_sheet("Playbook", 5)
pb["A1"] = "Targeting playbook for the next campaign"
pb["A1"].font = TITLE
pb["A2"] = "Uplift and CI columns are formulas linked to the Targeting and Segment Uplift sheets."
pb["A2"].font = NOTE
header(pb, 4, 1, ["Targeting cell", "Share of list", "Action", "E-mail", "Uplift if e-mailed\n($ per 1,000)",
                  "95% CI low\n($ per 1,000)", "95% CI high\n($ per 1,000)", "Why"],
       [26, 10, 44, 15, 15, 13, 13, 90])
pb.row_dimensions[4].height = 44
PLAY = {
    "Mens & Womens | Existing": ("Priority: always e-mail", "Mens E-Mail", "Largest uplift per customer; Men's e-mail picked in 96% of re-splits. Small cell (4% of list)."),
    "Mens & Womens | New": ("Priority: always e-mail", "Mens E-Mail", "Large uplift; CI is wide (small cell), but Men's e-mail picked in 87% of re-splits."),
    "Mens only | New": ("Priority: always e-mail", "Mens E-Mail", "Biggest cell with a clearly positive uplift (CI well above 0); new men's buyers barely buy without an e-mail."),
    "Womens only | New": ("E-mail; A/B test Womens vs Mens e-mail", "Womens E-Mail", "Only cell where the Women's e-mail beats the Men's (picked in 86% of re-splits). Confirm with a dedicated test before switching."),
    "Womens only | Existing": ("E-mail", "Mens E-Mail", "Positive uplift; Men's e-mail ahead but the pick is less stable (75%)."),
    "Mens only | Existing": ("Lowest priority: holdout test / lower frequency", "Mens E-Mail", "Uplift close to zero and CI includes 0. These customers already spend the most without an e-mail, so the e-mail mostly reaches people who would buy anyway."),
}
for i, cell in enumerate(nb_cells.assign(best=lambda d: d[["mens_uplift", "womens_uplift"]].max(axis=1))
                         .sort_values("best", ascending=False).index, start=5):
    action, email, why = PLAY[cell]
    t_row = 10 + CELLS.index(cell)
    u_row = cell_rows[(cell, email)]
    put(pb, f"A{i}", cell, font=BOLD)
    put(pb, f"B{i}", f"=Targeting!E{t_row}", PCT1)
    put(pb, f"C{i}", action)
    put(pb, f"D{i}", email)
    put(pb, f"E{i}", f"='Segment Uplift'!J{u_row}*1000", USD0)
    put(pb, f"F{i}", f"='Segment Uplift'!L{u_row}*1000", USD0)
    put(pb, f"G{i}", f"='Segment Uplift'!M{u_row}*1000", USD0)
    put(pb, f"H{i}", why)
    for col in "ABCDEFGH":
        pb[f"{col}{i}"].alignment = Alignment(wrap_text=True, vertical="center")
    pb.row_dimensions[i].height = 30
pb["A12"] = "Campaign-level decisions"
pb["A12"].font = Font(name=FONT, bold=True, size=11)
for i, txt in enumerate([
    "1. Default: send the Men's e-mail to everyone. Out-of-sample it earned the most (see Targeting, column G).",
    "2. Do not switch to a fully targeted 'best e-mail per cell' plan yet: it looked better in-sample only.",
    "3. Next test: Women's vs Men's e-mail for new women's-only buyers (the one stable exception).",
    "4. Keep a 10% no-e-mail holdout in every send, so incremental revenue can always be measured.",
    "5. For existing men's-only buyers, test lower frequency against a holdout before cutting them from sends.",
], start=13):
    pb[f"A{i}"] = txt

# =====================================================================================
# Sheet: Pivots (placeholder; PivotTables are added by src/finish_in_excel.py through Excel itself)
# =====================================================================================
pv = wb.create_sheet("Pivots", 6)
pv["A1"] = "PivotTables on the Data table (use the slicers to filter)"
pv["A1"].font = TITLE

# Final sheet order: analysis first, raw data and lookup lists last
order = ["About", "Campaign KPIs", "Segment Response", "Segment Uplift", "Targeting", "Playbook", "Pivots", "Data", "Lists"]
wb._sheets = [wb[name] for name in order]
XLSX.parent.mkdir(exist_ok=True)
wb.save(XLSX)
print("saved", XLSX)
