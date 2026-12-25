"""
02_build_workbook.py - builds data/CAC_ROI_Data.xlsx from data/_generated/*.csv

Sheets: README | one sheet per table (named Excel Tables tblXxx) | Data_Dictionary |
        Validation (live control-total formulas + independent Python values)
Run after 01_generate_data.py:   python scripts/02_build_workbook.py   (then recalculate once)
"""
from pathlib import Path
import json
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
GEN = ROOT / "data" / "_generated"
XLSX = ROOT / "data" / "CAC_ROI_Data.xlsx"

dfs = {
    "Customers": pd.read_csv(GEN / "Customers.csv", parse_dates=["Signup Date", "Churn Date"]),
    "Channels": pd.read_csv(GEN / "Channels.csv"),
    "Plans": pd.read_csv(GEN / "Plans.csv"),
    "Segments": pd.read_csv(GEN / "Segments.csv"),
    "Geography": pd.read_csv(GEN / "Geography.csv"),
    "ChannelSpend": pd.read_csv(GEN / "ChannelSpend.csv", parse_dates=["Month Start"]),
    "Targets": pd.read_csv(GEN / "Targets.csv", parse_dates=["Month Start"]),
    "KPI_Thresholds": pd.read_csv(GEN / "KPIThresholds.csv"),
}
TABLE_NAMES = {"Customers": "tblCustomers", "Channels": "tblChannels", "Plans": "tblPlans", "Segments": "tblSegments", "Geography": "tblGeography",
               "ChannelSpend": "tblChannelSpend", "Targets": "tblTargets", "KPI_Thresholds": "tblKPIThresholds"}

FONT = "Arial"
HDR_FILL = PatternFill("solid", fgColor="1F3864")
HDR_FONT = Font(name=FONT, bold=True, color="FFFFFF", size=10)
BODY = Font(name=FONT, size=10); BOLD = Font(name=FONT, size=10, bold=True)
TITLE = Font(name=FONT, size=16, bold=True, color="1F3864"); SUB = Font(name=FONT, size=11, bold=True, color="1F3864")
NOTE = Font(name=FONT, size=9, italic=True, color="595959")
THIN = Side(style="thin", color="BFBFBF"); BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
INR, INR2 = '"₹"#,##0', '"₹"#,##0.00'
PCT2, PCT3 = "0.00%", "0.000%"
DATE = "dd-mmm-yyyy"
FORMATS = {"Signup Date": DATE, "Churn Date": DATE, "Month Start": "mmm-yyyy", "Monthly Fee (INR)": INR, "Discount (INR)": INR2,
           "Revenue to Date (INR)": INR2, "Monthly Price (INR)": INR, "Extra Store Price (INR)": INR, "Gross Margin %": "0%", "Spend (INR)": INR,
           "Leads": "#,##0", "Trials": "#,##0", "Budget (INR)": INR, "Latitude": "0.0000", "Longitude": "0.0000"}
WIDTH_OVERRIDE = {"Basis": 70, "Typical Business": 36}

wb = Workbook(); ws_readme = wb.active; ws_readme.title = "README"
ranges = {}
for sheet, df in dfs.items():
    ws = wb.create_sheet(sheet)
    cols = list(df.columns); ws.append(cols)
    for row in df.itertuples(index=False):
        ws.append([None if (not isinstance(v, str) and pd.isna(v)) else (v.to_pydatetime() if isinstance(v, pd.Timestamp) else v) for v in row])
    n = len(df) + 1
    t = Table(displayName=TABLE_NAMES[sheet], ref=f"A1:{get_column_letter(len(cols))}{n}")
    t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True); ws.add_table(t)
    for j, c in enumerate(cols, 1):
        cell = ws.cell(1, j); cell.font = HDR_FONT; cell.fill = HDR_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        L = get_column_letter(j); fmt = FORMATS.get(c)
        if sheet == "KPI_Thresholds" and c in ("Good Threshold", "Warning Threshold"): fmt = "General"
        for r in range(2, n + 1):
            cell = ws.cell(r, j); cell.font = BODY
            if fmt: cell.number_format = fmt
        ws.column_dimensions[L].width = WIDTH_OVERRIDE.get(c, max(11, min(30, int(max(len(c), df[c].astype(str).str.len().max()) * 1.05) + 2)))
        ranges[(sheet, c)] = f"{sheet}!${L}$2:${L}${n}"
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "B2" if sheet == "Customers" else "A2"
R = lambda s, c: ranges[(s, c)]  # noqa: E731
F = "Customers"

# ---------------------------------------------------------------- Python reference values
fa, chn, pl, sg, geo, sp, tg = (dfs[k] for k in ["Customers", "Channels", "Plans", "Segments", "Geography", "ChannelSpend", "Targets"])
fx = fa.merge(pl, on="Plan ID").merge(geo, on="Geo ID")
yr = fa["Signup Date"].dt.year; syr = sp["Month Start"].dt.year
tot = fa.sum(numeric_only=True)
gp = float((fx["Revenue to Date (INR)"] * fx["Gross Margin %"]).sum())
checks = []
def add(section, label, formula, value, fmt="#,##0", tol=0.5):
    checks.append((section, label, formula, value, fmt, tol))

d = lambda y, m, dd: f"DATE({y},{m},{dd})"  # noqa: E731
n = len(fa) + 1
col = {c: get_column_letter(i + 1) for i, c in enumerate(fa.columns)}
V = lambda c, a=2, b=None: f"Customers!${col[c]}${a}:${col[c]}${b or n}"  # noqa: E731
S = "Row counts and keys"
add(S, "Rows in tblCustomers", f"=COUNTA({R(F,'Customer ID')})", len(fa))
add(S, "Duplicate Customer IDs (IDs are sorted, so compare each with the next)", f"=SUMPRODUCT(--({V('Customer ID',3)}={V('Customer ID',2,n-1)}))", 0)
for c_, dim in [("Channel ID", "Channels"), ("Plan ID", "Plans"), ("Segment ID", "Segments"), ("Geo ID", "Geography")]:
    add(S, f"Orphan {c_}s in fact", f"=SUMPRODUCT(--(COUNTIF({R(dim, c_)},{R(F, c_)})=0))", 0)
add(S, "Channel spend rows (36 months x 8 channels = 288)", f"=COUNTA({R('ChannelSpend','Channel ID')})", len(sp))
add(S, "Target rows (36 months x 8 channels = 288)", f"=COUNTA({R('Targets','Channel ID')})", len(tg))
add(S, "Spend or target rows with a Channel ID not in tblChannels",
    f"=SUMPRODUCT(--(COUNTIF({R('Channels','Channel ID')},{R('ChannelSpend','Channel ID')})=0))+SUMPRODUCT(--(COUNTIF({R('Channels','Channel ID')},{R('Targets','Channel ID')})=0))", 0)

S = "Consistency rules"
add(S, "Customers whose Revenue to Date differs from Monthly Fee x Months Active - Discount",
    f"=SUMPRODUCT(--(ABS({R(F,'Revenue to Date (INR)')}-({R(F,'Monthly Fee (INR)')}*{R(F,'Months Active')}-{R(F,'Discount (INR)')}))>0.01))", 0)
add(S, "Churned customers without a Churn Date, or Active customers with one",
    f"=COUNTIFS({R(F,'Status')},\"Churned\",{R(F,'Churn Date')},\"\")+COUNTIFS({R(F,'Status')},\"Active\",{R(F,'Churn Date')},\"<>\")", 0)
add(S, "Churn Date on or before Signup Date, or after 31-Dec-2025",
    f"=SUMPRODUCT(({R(F,'Status')}=\"Churned\")*({R(F,'Churn Date')}<={R(F,'Signup Date')}))+COUNTIF({R(F,'Churn Date')},\">\"&{d(2025,12,31)})", 0)
add(S, "Months Active above the months possible up to Dec 2025",
    f"=SUMPRODUCT(--({R(F,'Months Active')}>(2025-YEAR({R(F,'Signup Date')}))*12+12-MONTH({R(F,'Signup Date')})+1))", 0)
add(S, "Monthly Fee below the plan's list price",
    f"=SUMPRODUCT(--({R(F,'Monthly Fee (INR)')}<SUMIFS({R('Plans','Monthly Price (INR)')},{R('Plans','Plan ID')},{R(F,'Plan ID')})))", 0)
add(S, "Discount without a coupon, or coupon without a discount",
    f"=COUNTIFS({R(F,'Coupon Code')},\"No coupon\",{R(F,'Discount (INR)')},\">0\")+COUNTIFS({R(F,'Coupon Code')},\"DIWALI70\",{R(F,'Discount (INR)')},0)", 0)
add(S, "DIWALI70 coupon used outside 15-Oct-2024 to 30-Nov-2024",
    f"=COUNTIFS({R(F,'Coupon Code')},\"DIWALI70\",{R(F,'Signup Date')},\"<\"&{d(2024,10,15)})+COUNTIFS({R(F,'Coupon Code')},\"DIWALI70\",{R(F,'Signup Date')},\">\"&{d(2024,11,30)})", 0)
add(S, "Sign-ups outside 2023-2025, or Days to First Invoice outside 0-45",
    f"=COUNTIF({R(F,'Signup Date')},\"<\"&{d(2023,1,1)})+COUNTIF({R(F,'Signup Date')},\">\"&{d(2025,12,31)})+COUNTIF({R(F,'Days to First Invoice')},\"<0\")+COUNTIF({R(F,'Days to First Invoice')},\">45\")", 0)
cnt_m = fa.groupby([fa["Signup Date"].dt.to_period("M").dt.to_timestamp(), "Channel ID"]).size()
funnel_bad = int(sum(1 for _, r in sp.iterrows() if cnt_m.get((r["Month Start"], r["Channel ID"]), 0) > r["Trials"] or r["Trials"] > r["Leads"]))
add(S, "Channel-months where paying customers > Trials, or Trials > Leads",
    f"=SUMPRODUCT(--(COUNTIFS({R(F,'Channel ID')},{R('ChannelSpend','Channel ID')},{R(F,'Signup Date')},\">=\"&{R('ChannelSpend','Month Start')},"
    f"{R(F,'Signup Date')},\"<\"&DATE(YEAR({R('ChannelSpend','Month Start')}),MONTH({R('ChannelSpend','Month Start')})+1,1))>{R('ChannelSpend','Trials')}))+SUMPRODUCT(--({R('ChannelSpend','Trials')}>{R('ChannelSpend','Leads')}))", funnel_bad)

S = "Control totals"
add(S, "Total Customers acquired", f"=COUNTA({R(F,'Customer ID')})", len(fa))
add(S, "Churned Customers", f"=COUNTIF({R(F,'Status')},\"Churned\")", int((fa["Status"] == "Churned").sum()))
add(S, "Total Customer-Months (sum of Months Active)", f"=SUM({R(F,'Months Active')})", int(tot["Months Active"]))
add(S, "Total Revenue to Date (INR)", f"=SUM({R(F,'Revenue to Date (INR)')})", round(float(tot["Revenue to Date (INR)"]), 2), INR2, 0.01)
add(S, "Total Discount (INR)", f"=SUM({R(F,'Discount (INR)')})", round(float(tot["Discount (INR)"]), 2), INR2, 0.01)
add(S, "Total Gross Profit to Date (INR) = Revenue x Gross Margin % of the plan",
    f"=SUMPRODUCT(SUMIFS({R(F,'Revenue to Date (INR)')},{R(F,'Plan ID')},{R('Plans','Plan ID')})*{R('Plans','Gross Margin %')})", gp, INR2, 0.01)
add(S, "Total Marketing Spend (INR)", f"=SUM({R('ChannelSpend','Spend (INR)')})", float(sp["Spend (INR)"].sum()), INR, 0.5)
add(S, "Total Leads", f"=SUM({R('ChannelSpend','Leads')})", int(sp["Leads"].sum()))
add(S, "Total Trials", f"=SUM({R('ChannelSpend','Trials')})", int(sp["Trials"].sum()))
add(S, "Total Target New Customers", f"=SUM({R('Targets','Target New Customers')})", int(tg["Target New Customers"].sum()))
add(S, "Total Budget (INR)", f"=SUM({R('Targets','Budget (INR)')})", float(tg["Budget (INR)"].sum()), INR, 0.5)

S = "KPI ratios (from the control totals above)"
N_, CH_, CM_, RV_, SP_ = len(fa), int((fa["Status"] == "Churned").sum()), int(tot["Months Active"]), float(tot["Revenue to Date (INR)"]), float(sp["Spend (INR)"].sum())
arpu, churn, gmp = RV_ / CM_, CH_ / CM_, gp / RV_
cac = SP_ / N_; ltv = arpu * gmp / churn
K_GP = "{Total Gross Profit to Date (INR) = Revenue x Gross Margin % of the plan}"
ratio_defs = [
    ("CAC (INR) = Marketing Spend / Customers acquired", "{Total Marketing Spend (INR)}/{Total Customers acquired}", cac, INR2),
    ("ARPU (INR per month) = Revenue to Date / Customer-Months", "{Total Revenue to Date (INR)}/{Total Customer-Months (sum of Months Active)}", arpu, INR2),
    ("Monthly Churn % = Churned Customers / Customer-Months", "{Churned Customers}/{Total Customer-Months (sum of Months Active)}", churn, PCT3),
    ("Gross Margin % = Gross Profit / Revenue", K_GP + "/{Total Revenue to Date (INR)}", gmp, PCT2),
    ("LTV (INR) = ARPU x Gross Margin % / Monthly Churn %",
     "({Total Revenue to Date (INR)}/{Total Customer-Months (sum of Months Active)})*(" + K_GP + "/{Total Revenue to Date (INR)})/({Churned Customers}/{Total Customer-Months (sum of Months Active)})", ltv, INR2),
    ("LTV:CAC = LTV / CAC", "{LTV (INR) = ARPU x Gross Margin % / Monthly Churn %}/{CAC (INR) = Marketing Spend / Customers acquired}", ltv / cac, "0.0000"),
    ("CAC Payback (months) = CAC / (ARPU x Gross Margin %)",
     "{CAC (INR) = Marketing Spend / Customers acquired}/({ARPU (INR per month) = Revenue to Date / Customer-Months}*{Gross Margin % = Gross Profit / Revenue})", cac / (arpu * gmp), "0.0000"),
    ("Realised ROI % = (Gross Profit to Date - Spend) / Spend", "(" + K_GP + "-{Total Marketing Spend (INR)})/{Total Marketing Spend (INR)}", (gp - SP_) / SP_, PCT2),
    ("Trial-to-Paid % = Customers / Trials", "{Total Customers acquired}/{Total Trials}", N_ / sp["Trials"].sum(), PCT2),
    ("Lead-to-Trial % = Trials / Leads", "{Total Trials}/{Total Leads}", sp["Trials"].sum() / sp["Leads"].sum(), PCT2),
    ("Target Achievement % = Customers / Target New Customers", "{Total Customers acquired}/{Total Target New Customers}", N_ / tg["Target New Customers"].sum(), PCT2),
    ("Budget Utilisation % = Spend / Budget", "{Total Marketing Spend (INR)}/{Total Budget (INR)}", SP_ / tg["Budget (INR)"].sum(), PCT2),
]
for label, expr, val, fmt in ratio_defs:
    add(S, label, "RATIO:" + expr, float(val), fmt, 0.000001 if fmt not in (INR2, "#,##0") else 0.01)

S = "Breakdowns (SUMIFS / COUNTIFS / SUMPRODUCT)"
dr = lambda c_, y: f"{c_},\">=\"&{d(y,1,1)},{c_},\"<=\"&{d(y,12,31)}"  # noqa: E731
for y in (2023, 2024, 2025):
    add(S, f"Customers acquired {y}", f"=COUNTIFS({dr(R(F,'Signup Date'), y)})", int((yr == y).sum()))
for y in (2023, 2024, 2025):
    add(S, f"Marketing Spend {y}", f"=SUMIFS({R('ChannelSpend','Spend (INR)')},{dr(R('ChannelSpend','Month Start'), y)})", float(sp.loc[syr == y, "Spend (INR)"].sum()), INR)
for cid, nm in [("CH07", "Events & Trade Shows"), ("CH02", "Meta Ads"), ("CH05", "CA Partner Referrals")]:
    q = fx[fx["Channel ID"] == cid]
    add(S, f"Customers - {nm} ({cid})", f"=COUNTIF({R(F,'Channel ID')},\"{cid}\")", len(q))
    add(S, f"Spend - {nm} ({cid})", f"=SUMIFS({R('ChannelSpend','Spend (INR)')},{R('ChannelSpend','Channel ID')},\"{cid}\")", float(sp.loc[sp["Channel ID"] == cid, "Spend (INR)"].sum()), INR)
    add(S, f"Gross Profit to Date - {nm} ({cid})",
        f"=SUMPRODUCT(SUMIFS({R(F,'Revenue to Date (INR)')},{R(F,'Channel ID')},\"{cid}\",{R(F,'Plan ID')},{R('Plans','Plan ID')})*{R('Plans','Gross Margin %')})",
        float((q["Revenue to Date (INR)"] * q["Gross Margin %"]).sum()), INR2, 0.01)
add(S, "Customers with coupon DIWALI70", f"=COUNTIF({R(F,'Coupon Code')},\"DIWALI70\")", int((fa["Coupon Code"] == "DIWALI70").sum()))
add(S, "Churned customers with coupon DIWALI70", f"=COUNTIFS({R(F,'Coupon Code')},\"DIWALI70\",{R(F,'Status')},\"Churned\")",
    int(((fa["Coupon Code"] == "DIWALI70") & (fa["Status"] == "Churned")).sum()))
add(S, "Customers who signed up from 1-Jul-2024 (WhatsApp onboarding)", f"=COUNTIF({R(F,'Signup Date')},\">=\"&{d(2024,7,1)})", int((fa["Signup Date"] >= "2024-07-01").sum()))
add(S, "Sum of Days to First Invoice, sign-ups from 1-Jul-2024", f"=SUMIFS({R(F,'Days to First Invoice')},{R(F,'Signup Date')},\">=\"&{d(2024,7,1)})",
    int(fa.loc[fa["Signup Date"] >= "2024-07-01", "Days to First Invoice"].sum()))
add(S, "Customers acquired in March (all years)", f"=SUMPRODUCT(--(MONTH({R(F,'Signup Date')})=3))", int((fa["Signup Date"].dt.month == 3).sum()))
add(S, "Revenue to Date - Pro plan customers (via Plans lookup)",
    f"=SUMPRODUCT(SUMIFS({R(F,'Revenue to Date (INR)')},{R(F,'Plan ID')},{R('Plans','Plan ID')})*({R('Plans','Plan')}=\"Pro\"))",
    round(float(fx.loc[fx["Plan"] == "Pro", "Revenue to Date (INR)"].sum()), 2), INR2, 0.01)
add(S, "Customers - South region (via Geography lookup)",
    f"=SUMPRODUCT(COUNTIF({R(F,'Geo ID')},{R('Geography','Geo ID')})*({R('Geography','Region')}=\"South\"))", int((fx["Region"] == "South").sum()))

# ---------------------------------------------------------------- Validation sheet
ws = wb.create_sheet("Validation")
ws["A1"] = "Validation - control totals (live formulas)"; ws["A1"].font = TITLE
ws["A2"] = ("Column C recalculates from the data sheets. Column D holds the same figure computed independently in Python by "
            "02_build_workbook.py (a fixed reference value). Column F shows OK when C and D agree within the tolerance in E.")
ws["A2"].font = NOTE; ws.merge_cells("A2:F2"); ws["A2"].alignment = Alignment(wrap_text=True, vertical="top"); ws.row_dimensions[2].height = 30
row = 4
for j, h in enumerate(["#", "Check", "Excel formula result", "Python value", "Tolerance", "Status"], 1):
    c = ws.cell(row, j, h); c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = Alignment(horizontal="center"); c.border = BOX
row += 1; cell_of = {}; section = None; k = 0; first = row
for sec, label, formula, val, fmt, tol in checks:
    if sec != section:
        section = sec; c = ws.cell(row, 1, sec); c.font = SUB
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6); row += 1
    k += 1
    if formula.startswith("RATIO:"):
        expr = formula[6:]
        for lab_ in sorted(cell_of, key=len, reverse=True):
            expr = expr.replace("{" + lab_ + "}", cell_of[lab_])
        assert "{" not in expr, expr
        formula = f"=IFERROR({expr},0)"
    ws.cell(row, 1, k).font = BODY; ws.cell(row, 2, label).font = BODY
    c = ws.cell(row, 3, formula); c.number_format = fmt; c.font = BODY
    c = ws.cell(row, 4, val); c.number_format = fmt; c.font = Font(name=FONT, size=10, color="0000FF")
    ws.cell(row, 5, tol).font = BODY
    c = ws.cell(row, 6, f'=IF(ABS(C{row}-D{row})<=E{row},"OK","CHECK")'); c.font = BOLD; c.alignment = Alignment(horizontal="center")
    for j in range(1, 7): ws.cell(row, j).border = BOX
    cell_of[label] = f"C{row}"; row += 1
last = row - 1; row += 1
ws.cell(row, 2, "Checks passed").font = BOLD; ws.cell(row, 3, f'=COUNTIF(F{first}:F{last},"OK")').font = BOLD
ws.cell(row + 1, 2, "Checks needing attention").font = BOLD; ws.cell(row + 1, 3, f'=COUNTIF(F{first}:F{last},"CHECK")').font = BOLD
ws.cell(row + 3, 2, "Blue numbers in column D are fixed reference values written by the Python build script; columns C and F are live formulas.").font = NOTE
for L, w in zip("ABCDEF", [5, 88, 22, 22, 11, 10]): ws.column_dimensions[L].width = w
ws.freeze_panes = "A5"

# ---------------------------------------------------------------- Data_Dictionary
DICT = {
 "Customers": [
  ("Customer ID", "Text", "Primary key. One row = one paying customer. Numbered in sign-up order."),
  ("Signup Date", "Date", "Date the customer started their first paid month (after the 14-day free trial)."),
  ("Channel ID", "Text", "Foreign key to tblChannels: the acquisition channel credited with the customer."),
  ("Plan ID", "Text", "Foreign key to tblPlans: subscription plan."),
  ("Segment ID", "Text", "Foreign key to tblSegments: type of business."),
  ("Geo ID", "Text", "Foreign key to tblGeography: city of the business."),
  ("Coupon Code", "Text", "'DIWALI70' (70% off the first 3 months, 15-Oct to 30-Nov-2024) or 'No coupon'."),
  ("Stores", "Whole number", "Number of shops or outlets on the account."),
  ("Days to First Invoice", "Whole number", "Days from sign-up until the customer sent their first GST invoice (activation)."),
  ("Monthly Fee (INR)", "Currency", "List monthly fee: plan price plus extra-store charges, excluding GST."),
  ("Months Active", "Whole number", "Months billed from sign-up until churn or 31-Dec-2025 (at least 1)."),
  ("Status", "Text", "Active (still paying on 31-Dec-2025) or Churned (cancelled)."),
  ("Churn Date", "Date", "Date the subscription ended. Blank for Active customers."),
  ("Discount (INR)", "Currency (2 dp)", "Total coupon discount given. 0 if no coupon."),
  ("Revenue to Date (INR)", "Currency (2 dp)", "Monthly Fee x Months Active - Discount: subscription revenue collected up to 31-Dec-2025."),
 ],
 "Channels": [
  ("Channel ID", "Text", "Primary key (CH01 ... CH08)."), ("Channel", "Text", "Acquisition channel."),
  ("Channel Group", "Text", "Paid Digital, Direct Sales, Partner, Referral, Offline or Organic."),
  ("Cost Model", "Text", "What the marketing spend of the channel pays for."), ("Paid Media", "Text (Yes/No)", "Yes for Google, Meta and YouTube ads."),
 ],
 "Plans": [
  ("Plan ID", "Text", "Primary key (PL1 ... PL3)."), ("Plan", "Text", "Starter, Growth or Pro."), ("Monthly Price (INR)", "Currency", "List price per month, excluding GST."),
  ("Extra Store Price (INR)", "Currency", "Monthly charge for each store above the number included."), ("Gross Margin %", "Percentage", "Revenue left after hosting, payment-gateway and support costs."),
  ("Stores Included", "Whole number", "Stores included in the plan price."),
 ],
 "Segments": [
  ("Segment ID", "Text", "Primary key (S1 ... S6)."), ("Segment", "Text", "Type of business."), ("Typical Business", "Text", "Examples of businesses in the segment."),
 ],
 "Geography": [
  ("Geo ID", "Text", "Primary key (G01 ... G20)."), ("City", "Text", "City name."), ("State", "Text", "Indian state or union territory."),
  ("Region", "Text", "South, West, North or East."), ("City Tier", "Text", "Tier 1, Tier 2 or Tier 3."),
  ("Latitude", "Decimal", "Latitude of the city (for map visuals)."), ("Longitude", "Decimal", "Longitude of the city (for map visuals)."),
 ],
 "ChannelSpend": [
  ("Month Start", "Date", "First day of the month."), ("Channel ID", "Text", "Channel (matches tblChannels[Channel ID])."),
  ("Spend (INR)", "Currency", "Marketing and sales spend of the channel in the month, excluding GST."),
  ("Leads", "Whole number", "Sign-up enquiries (app installs, forms, calls) from the channel."), ("Trials", "Whole number", "Leads who started the 14-day free trial."),
 ],
 "Targets": [
  ("Month Start", "Date", "First day of the month."), ("Channel ID", "Text", "Channel (matches tblChannels[Channel ID])."),
  ("Target New Customers", "Whole number", "Planned paying customers from the channel in the month."),
  ("Budget (INR)", "Currency", "Approved spend for the channel and month."),
 ],
 "KPI_Thresholds": [
  ("KPI", "Text", "Name of the KPI (matches the DAX measure name)."), ("Direction", "Text", "Higher is better / Lower is better / Closer to 100% is better."),
  ("Good Threshold", "Number", "Value at which the KPI is shown green (for budget: allowed deviation from 100%)."),
  ("Warning Threshold", "Number", "Value at which the KPI turns red (between the two it is amber)."),
  ("Basis", "Text", "Where the threshold comes from (all are business judgements made for this project)."),
 ],
}
wd = wb.create_sheet("Data_Dictionary"); wd["A1"] = "Data Dictionary"; wd["A1"].font = TITLE
for j, h in enumerate(["Table (Excel Table name)", "Column", "Data Type", "Description", "Example"], 1):
    c = wd.cell(3, j, h); c.font = HDR_FONT; c.fill = HDR_FILL; c.border = BOX
r = 4
for sheet, cols in DICT.items():
    df = dfs[sheet]; assert [c for c, _, _ in cols] == list(df.columns), sheet
    for col, typ, desc in cols:
        ex = df[col].dropna().iloc[0]
        if isinstance(ex, pd.Timestamp): ex = ex.strftime("%d-%b-%Y")
        elif hasattr(ex, "item"): ex = ex.item()
        for j, v in enumerate([f"{sheet} ({TABLE_NAMES[sheet]})", col, typ, desc, ex], 1):
            c = wd.cell(r, j, v); c.font = BODY; c.border = BOX; c.alignment = Alignment(wrap_text=True, vertical="top")
        r += 1
for L, w in zip("ABCDE", [34, 24, 16, 80, 40]): wd.column_dimensions[L].width = w
wd.freeze_panes = "A4"

# ---------------------------------------------------------------- README
ws = ws_readme
ws["A1"] = "Customer Acquisition Cost and ROI Analysis - Sample Dataset"; ws["A1"].font = TITLE
ws["A2"] = "Teks Academy Data Analytics Mini Project  |  Microsoft Excel + Power BI"; ws["A2"].font = SUB
lines = [
    ("Company", "Khata Cloud (fictional), a Pune-based SaaS company selling GST billing, inventory and accounting software to small Indian businesses on monthly plans."),
    ("Business problem", "Khata Cloud spends lakhs a month on eight acquisition channels. Management wants to know what a customer costs in each channel, which "
                         "channels bring customers worth more than they cost (LTV:CAC), how fast spend pays back, what drives churn, and whether targets and budgets are met."),
    ("Period covered", "Customers who signed up from January 2023 to December 2025 (36 months); revenue collected up to 31-Dec-2025."),
    ("Currency / locale", "Indian Rupees (INR, excluding GST); customers in 20 Indian cities in 4 regions."),
    ("Grain of the fact table", "One row in tblCustomers = one paying customer, with plan, channel, activation, months active and revenue to date. "
                                "Spend, leads and trials are monthly by channel in tblChannelSpend."),
    ("Model", "Star schema: tblCustomers (fact) joined to tblChannels, tblPlans, tblSegments and tblGeography on their ID columns. "
              "tblChannelSpend and tblTargets (month x channel) and tblKPIThresholds are lookup tables used by the KPI measures."),
    ("Data", "Synthetic data generated by scripts/01_generate_data.py (fixed random seed, so it can be reproduced exactly). Findings describe this dataset, not a real company."),
    ("How to use", "Do not rename the Excel Tables (tblXxx) or their columns: the Power Query code loads them by name. To add data, type new rows directly under a table, then refresh Power BI."),
]
r = 4
for kx, v in lines:
    ws.cell(r, 1, kx).font = BOLD; c = ws.cell(r, 2, v); c.font = BODY; c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[r].height = 15 * max(1, len(v) // 95 + 1); r += 1
r += 1; ws.cell(r, 1, "Sheet guide").font = SUB; r += 1
for j, h in enumerate(["Sheet", "Contents", "Excel Table", "Rows"], 1):
    c = ws.cell(r, j, h); c.font = HDR_FONT; c.fill = HDR_FILL; c.border = BOX
r += 1
guide = [
    ("Customers", "Fact table: one row per paying customer with channel, plan, segment, city, coupon, stores, activation, months active, status and revenue to date.", "tblCustomers", len(fa)),
    ("Channels", "Dimension: channel, channel group, cost model and paid-media flag.", "tblChannels", len(chn)),
    ("Plans", "Dimension: plan, monthly price, extra-store price, gross margin and stores included.", "tblPlans", len(pl)),
    ("Segments", "Dimension: type of business.", "tblSegments", len(sg)),
    ("Geography", "Dimension: city, state, region, city tier, latitude/longitude.", "tblGeography", len(geo)),
    ("ChannelSpend", "Lookup: monthly marketing spend, leads and trials per channel.", "tblChannelSpend", len(sp)),
    ("Targets", "Lookup: monthly target new customers and budget per channel.", "tblTargets", len(tg)),
    ("KPI_Thresholds", "Lookup: good / warning limits for traffic-light colours.", "tblKPIThresholds", len(dfs["KPI_Thresholds"])),
    ("Data_Dictionary", "Column, data type, description and example for every table.", "-", "-"),
    ("Validation", "Control totals and data-quality checks as live Excel formulas, compared with values computed in Python.", "-", "-"),
]
for g_ in guide:
    for j, v in enumerate(g_, 1):
        c = ws.cell(r, j, v); c.font = BODY; c.border = BOX; c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[r].height = 28; r += 1
ws.column_dimensions["A"].width = 24; ws.column_dimensions["B"].width = 100; ws.column_dimensions["C"].width = 22; ws.column_dimensions["D"].width = 9
wb.move_sheet("Data_Dictionary", offset=-1)
wb.save(XLSX)
json.dump({lab_: val for _, lab_, _, val, _, _ in checks}, open(GEN / "validation_python_values.json", "w"), indent=1, default=float)
print("saved", XLSX, "| checks:", len(checks))
