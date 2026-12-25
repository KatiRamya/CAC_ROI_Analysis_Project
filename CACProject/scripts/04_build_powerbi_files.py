"""
04_build_powerbi_files.py - writes the DAX measure files and the DAX unit-test query.
  powerbi/03_DAX_Measures.dax  |  powerbi/04_DAX_Query_View_Create_All_Measures.dax  |  powerbi/05_DAX_Unit_Tests.dax
Run after 03_compute_metrics.py.
"""
from pathlib import Path
import json, importlib.util
import numpy as np

ROOT = Path(__file__).resolve().parents[1]
PBI = ROOT / "powerbi"
spec = importlib.util.spec_from_file_location("cm", ROOT / "scripts" / "03_compute_metrics.py")
cm = importlib.util.module_from_spec(spec); spec.loader.exec_module(cm)

INR0, INR2, PCT1, PCT2, PCT3, N0, N1, N2 = "₹#,##0", "₹#,##0.00", "0.0%", "0.00%", "0.000%", "#,##0", "#,##0.0", "0.00"
F1, F2, F3, F4, F5, F6 = ("1. Base KPIs", "2. Unit Economics and Ratios", "3. Time Intelligence", "4. Target vs Actual", "5. Ranking", "6. Display and Colour")
W = "Customers"
TREAT_S = "    TREATAS ( VALUES ( Channels[Channel ID] ), ChannelSpend[Channel ID] ),\n    TREATAS ( VALUES ( 'Date'[Date] ), ChannelSpend[Month Start] )"
TREAT_T = "    TREATAS ( VALUES ( Channels[Channel ID] ), Targets[Channel ID] ),\n    TREATAS ( VALUES ( 'Date'[Date] ), Targets[Month Start] )"
MEASURES = [
 ("Customers", f"COUNTROWS ( {W} )", N0, F1, "Paying customers acquired."),
 ("Active Customers", f"CALCULATE ( [Customers], {W}[Status] = \"Active\" )", N0, F1, "Customers still paying on 31-Dec-2025."),
 ("Churned Customers", f"SUM ( {W}[Is Churned] )", N0, F1, "Customers who cancelled."),
 ("Customer-Months", f"SUM ( {W}[Months Active] )", N0, F1, "Billed months: the exposure used for churn and ARPU."),
 ("Revenue to Date", f"SUM ( {W}[Revenue to Date (INR)] )", INR0, F1, "Subscription revenue collected up to 31-Dec-2025."),
 ("Gross Profit to Date", f"SUM ( {W}[Gross Profit to Date (INR)] )", INR0, F1, "Revenue x plan gross margin."),
 ("Discount Given", f"SUM ( {W}[Discount (INR)] )", INR0, F1, "Coupon discounts."),
 ("Marketing Spend", f"CALCULATE (\n    SUM ( ChannelSpend[Spend (INR)] ),\n{TREAT_S}\n)", INR0, F1, "Spend of the channels and months in context."),
 ("Leads", f"CALCULATE (\n    SUM ( ChannelSpend[Leads] ),\n{TREAT_S}\n)", N0, F1, "Leads of the channels and months in context."),
 ("Trials", f"CALCULATE (\n    SUM ( ChannelSpend[Trials] ),\n{TREAT_S}\n)", N0, F1, "Free trials of the channels and months in context."),

 ("CAC", "DIVIDE ( [Marketing Spend], [Customers] )", INR0, F2, "Customer acquisition cost: spend per paying customer (by channel and time only)."),
 ("ARPU", "DIVIDE ( [Revenue to Date], [Customer-Months] )", INR0, F2, "Average revenue per customer per billed month."),
 ("Monthly Churn %", "DIVIDE ( [Churned Customers], [Customer-Months] )", PCT2, F2, "Share of customers who cancel in an average month."),
 ("Gross Margin %", "DIVIDE ( [Gross Profit to Date], [Revenue to Date] )", PCT1, F2, "Gross profit as a share of revenue."),
 ("LTV", "DIVIDE ( [ARPU] * [Gross Margin %], [Monthly Churn %] )", INR0, F2, "Lifetime value: gross profit per month divided by monthly churn."),
 ("LTV:CAC", "DIVIDE ( [LTV], [CAC] )", N2, F2, "Lifetime value per rupee of acquisition cost."),
 ("CAC Payback (months)", "DIVIDE ( [CAC], [ARPU] * [Gross Margin %] )", N1, F2, "Months of gross profit needed to recover CAC."),
 ("Realised ROI %", "DIVIDE ( [Gross Profit to Date] - [Marketing Spend], [Marketing Spend] )", PCT1, F2, "Gross profit collected so far against spend."),
 ("Trial-to-Paid %", "DIVIDE ( [Customers], [Trials] )", PCT1, F2, "Share of free trials that became paying customers."),
 ("Lead-to-Trial %", "DIVIDE ( [Trials], [Leads] )", PCT1, F2, "Share of leads who started a free trial."),
 ("Avg Days to First Invoice", f"AVERAGE ( {W}[Days to First Invoice] )", N1, F2, "Average days from sign-up to the first invoice (activation)."),
 ("6-Month Survival %", f"DIVIDE (\n    CALCULATE ( [Customers], {W}[6M Survival] = \"Survived\" ),\n    CALCULATE ( [Customers], {W}[6M Survival] <> \"Not yet eligible\" )\n)",
  PCT1, F2, "Share of eligible customers still paying after 6 months."),
 ("Revenue per Customer", "DIVIDE ( [Revenue to Date], [Customers] )", INR0, F2, "Revenue to date per customer."),

 ("Customers YTD", "TOTALYTD ( [Customers], 'Date'[Date] )", N0, F3, "Customers from 1 January to the latest date in context."),
 ("Customers LY", "CALCULATE ( [Customers], SAMEPERIODLASTYEAR ( 'Date'[Date] ) )", N0, F3, "Customers in the same period last year."),
 ("Customers YoY %", "VAR Prev = [Customers LY]\nRETURN\n    IF ( NOT ISBLANK ( Prev ), DIVIDE ( [Customers] - Prev, Prev ) )", PCT1, F3, "Growth in new customers versus last year."),
 ("Spend LY", "CALCULATE ( [Marketing Spend], SAMEPERIODLASTYEAR ( 'Date'[Date] ) )", INR0, F3, "Spend in the same period last year."),
 ("CAC LY", "CALCULATE ( [CAC], SAMEPERIODLASTYEAR ( 'Date'[Date] ) )", INR0, F3, "CAC in the same period last year."),
 ("CAC YoY %", "VAR Prev = [CAC LY]\nRETURN\n    IF ( NOT ISBLANK ( Prev ), DIVIDE ( [CAC] - Prev, Prev ) )", PCT1, F3, "Change in CAC versus last year."),
 ("Customers 3M Rolling", "VAR Last3Months =\n    DATESINPERIOD ( 'Date'[Date], MAX ( 'Date'[Date] ), -3, MONTH )\nRETURN\n    CALCULATE ( [Customers], Last3Months )",
  N0, F3, "Customers over the last three months (smooths monthly noise)."),

 ("Target New Customers", f"CALCULATE (\n    SUM ( Targets[Target New Customers] ),\n{TREAT_T}\n)", N0, F4, "Target for the channels and months in context."),
 ("Budget", f"CALCULATE (\n    SUM ( Targets[Budget (INR)] ),\n{TREAT_T}\n)", INR0, F4, "Approved spend for the channels and months in context."),
 ("Target Achievement %", "DIVIDE ( [Customers], [Target New Customers] )", PCT1, F4, "Customers as a share of target."),
 ("Budget Utilisation %", "DIVIDE ( [Marketing Spend], [Budget] )", PCT1, F4, "Spend as a share of budget."),

 ("Channel LTV:CAC Rank", "IF (\n    ISINSCOPE ( Channels[Channel] ),\n    RANKX ( ALLSELECTED ( Channels[Channel] ), [LTV:CAC], , DESC, DENSE )\n)",
  N0, F5, "Rank of a channel by LTV:CAC among the channels shown."),
 ("City Customers Rank", "IF (\n    ISINSCOPE ( Geography[City] ),\n    RANKX ( ALLSELECTED ( Geography[City] ), [Customers], , DESC, DENSE )\n)",
  N0, F5, "Rank of a city by customers acquired among the cities shown."),

 ("Report Title", "VAR Yrs =\n    CONCATENATEX ( VALUES ( 'Date'[Year] ), 'Date'[Year], \", \", 'Date'[Year], ASC )\nVAR Sel = IF ( ISFILTERED ( 'Date'[Year] ), Yrs, \"2023 - 2025\" )\nRETURN\n    \"Acquisition and ROI | \" & Sel",
  None, F6, "Dynamic page title showing the selected years."),
 ("Customers vs LY Label", "VAR Yoy = [Customers YoY %]\nRETURN\n    IF (\n        ISBLANK ( Yoy ),\n        \"No prior-year data\",\n        IF ( Yoy >= 0, \"▲ \", \"▼ \" ) & FORMAT ( ABS ( Yoy ), \"0.0%\" ) & \" vs last year\"\n    )",
  None, F6, "Text for KPI cards, e.g. ▲ 23.0% vs last year."),
 ("LTV:CAC Colour", "VAR R = [LTV:CAC]\nVAR Good =\n    LOOKUPVALUE ( KPIThresholds[Good Threshold], KPIThresholds[KPI], \"LTV:CAC\" )\nVAR Warn =\n    LOOKUPVALUE ( KPIThresholds[Warning Threshold], KPIThresholds[KPI], \"LTV:CAC\" )\nRETURN\n    SWITCH (\n        TRUE (),\n        ISBLANK ( R ), BLANK (),\n        R >= Good, \"#2E7D32\",\n        R >= Warn, \"#F9A825\",\n        \"#C62828\"\n    )",
  None, F6, "Traffic-light colour from KPIThresholds (green from 3x, amber from 1x, red below)."),
 ("Payback Colour", "VAR P = [CAC Payback (months)]\nVAR Good =\n    LOOKUPVALUE ( KPIThresholds[Good Threshold], KPIThresholds[KPI], \"CAC Payback (months)\" )\nVAR Warn =\n    LOOKUPVALUE ( KPIThresholds[Warning Threshold], KPIThresholds[KPI], \"CAC Payback (months)\" )\nRETURN\n    SWITCH (\n        TRUE (),\n        ISBLANK ( P ), BLANK (),\n        P <= Good, \"#2E7D32\",\n        P <= Warn, \"#F9A825\",\n        \"#C62828\"\n    )",
  None, F6, "Green up to 12 months, amber up to 24, red beyond (thresholds from KPIThresholds)."),
]
assert len(MEASURES) == 40 and len({m[0] for m in MEASURES}) == 40, len(MEASURES)


def indent(expr, n=4):
    lines = expr.split("\n"); return lines[0] + "".join("\n" + " " * n + l for l in lines[1:])


out = ["// =====================================================================================",
       "//  DAX measures - all 40, stored in the _Measures table",
       "//  Create the table first: Home > Enter data > name it _Measures > Load. Fastest way to create",
       "//  everything: 04_DAX_Query_View_Create_All_Measures.dax. Then set each measure's Format and",
       "//  Display folder (Model view > select measures > Properties pane) as listed below.",
       "// ====================================================================================="]
folder = None
for name, expr, fmt, fol, desc in MEASURES:
    if fol != folder:
        folder = fol; out += ["", f"// ---------------- Display folder: {fol} ----------------"]
    out += ["", f"// {desc}", f"// Format: {fmt or 'Text'}   |   Folder: {fol}", f"{name} =", "    " + indent(expr)]
(PBI / "03_DAX_Measures.dax").write_text("\n".join(out) + "\n", encoding="utf-8")

q = ["// =====================================================================================",
     "//  Create ALL 40 measures in one step with DAX query view (Power BI Desktop)",
     "//",
     "//  1. Create an empty table called _Measures (Home > Enter data > Name: _Measures > Load).",
     "//  2. Open DAX query view (left-hand icon bar), open a new query tab and paste this file.",
     "//  3. Click Run (or press F5). The query at the bottom returns a small table by year -",
     "//     this proves every measure in the DEFINE block works before anything is saved.",
     "//  4. Click 'Update model with changes' in the command bar above the editor. Power BI adds",
     "//     every DEFINE MEASURE to the model in one go (the /// lines become measure descriptions).",
     "//     Individual measures also show an 'Update model: Add new measure' CodeLens link.",
     "//  5. In Model view select measures (Ctrl+click) and set Format and Display folder from the",
     "//     list in 03_DAX_Measures.dax. The query tab can then be closed.",
     "// =====================================================================================",
     "DEFINE"]
for name, expr, fmt, fol, desc in MEASURES:
    q += [f"    /// {desc}", f"    MEASURE '_Measures'[{name}] =", "        " + indent(expr, 8), ""]
q += ["EVALUATE", "    SUMMARIZECOLUMNS (", "        'Date'[Year],", "        \"Customers\", [Customers],", "        \"Marketing Spend\", [Marketing Spend],",
      "        \"CAC\", [CAC],", "        \"ARPU\", [ARPU],", "        \"Monthly Churn %\", [Monthly Churn %],", "        \"LTV:CAC\", [LTV:CAC],",
      "        \"CAC Payback (months)\", [CAC Payback (months)],", "        \"Realised ROI %\", [Realised ROI %],", "        \"Customers YoY %\", [Customers YoY %]",
      "    )", "ORDER BY 'Date'[Year]"]
(PBI / "04_DAX_Query_View_Create_All_Measures.dax").write_text("\n".join(q) + "\n", encoding="utf-8")

# ---------------------------------------------------------------- expected values (Python)
d = cm.load(); m, sp, tg = d["m"], d["sp"], d["tg"]; K = cm.kpis
S = lambda q: (q["Spend (INR)"].sum(), q["Trials"].sum(), q["Leads"].sum())  # noqa: E731
A = K(m, *S(sp))
y25, y24 = m[m.Year == 2025], m[m.Year == 2024]
s25, s24 = sp[sp.Year == 2025], sp[sp.Year == 2024]
q4 = m[(m.Year == 2025) & (m["Month No"].isin([10, 11, 12]))]
tg25 = tg[tg.Year == 2025]
cc = {c: K(m[m.Channel == c], *S(sp[sp.Channel == c]))["LTV:CAC"] for c in d["ch"]["Channel"]}
loss = int(sum(1 for v in cc.values() if v < 1))
rv = m["Revenue to Date (INR)"]; tot = rv.sum(); srt = np.sort(rv.values)[::-1]; cumv = np.cumsum(srt)
cum_at = {v: cumv[np.searchsorted(-srt, -v, side="right") - 1] for v in np.unique(srt)}
class_a = int(sum(cum_at[v] / tot <= 0.80 for v in rv))
TC, BU = int(tg["Target New Customers"].sum()), float(tg["Budget (INR)"].sum())
ev, mt = m[m.Channel == "Events & Trade Shows"], m[m.Channel == "Meta Ads"]
ob = m[(m["Signup Date"] >= "2024-07-01")]; pre = m[(m["Signup Date"] < "2024-07-01")]
TESTS = [
 ("Customers", A["Customers"], "[Customers]", 0), ("Active Customers", A["Active Customers"], "[Active Customers]", 0),
 ("Churned Customers", A["Churned Customers"], "[Churned Customers]", 0), ("Customer-Months", A["Customer-Months"], "[Customer-Months]", 0),
 ("Revenue to Date", A["Revenue to Date"], "[Revenue to Date]", 0.01), ("Gross Profit to Date", A["Gross Profit to Date"], "[Gross Profit to Date]", 0.01),
 ("Discount Given", A["Discount"], "[Discount Given]", 0.01), ("Marketing Spend", A["Marketing Spend"], "[Marketing Spend]", 0.5),
 ("Leads", A["Leads"], "[Leads]", 0), ("Trials", A["Trials"], "[Trials]", 0),
 ("CAC", A["CAC"], "[CAC]", 1e-4), ("ARPU", A["ARPU"], "[ARPU]", 1e-4), ("Monthly Churn %", A["Monthly Churn %"], "[Monthly Churn %]", 1e-8),
 ("Gross Margin %", A["Gross Margin %"], "[Gross Margin %]", 1e-8), ("LTV", A["LTV"], "[LTV]", 1e-3), ("LTV:CAC", A["LTV:CAC"], "[LTV:CAC]", 1e-6),
 ("CAC Payback (months)", A["CAC Payback (months)"], "[CAC Payback (months)]", 1e-6), ("Realised ROI %", A["Realised ROI %"], "[Realised ROI %]", 1e-7),
 ("Trial-to-Paid %", A["Trial-to-Paid %"], "[Trial-to-Paid %]", 1e-7), ("Lead-to-Trial %", A["Lead-to-Trial %"], "[Lead-to-Trial %]", 1e-7),
 ("Avg Days to First Invoice", A["Avg Days to First Invoice"], "[Avg Days to First Invoice]", 1e-6), ("6-Month Survival %", A["6-Month Survival %"], "[6-Month Survival %]", 1e-7),
 ("Target New Customers", TC, "[Target New Customers]", 0), ("Budget", BU, "[Budget]", 0.5),
 ("Target Achievement %", A["Customers"] / TC, "[Target Achievement %]", 1e-7), ("Budget Utilisation %", A["Marketing Spend"] / BU, "[Budget Utilisation %]", 1e-7),
 ("Customers, Year 2025", len(y25), "CALCULATE ( [Customers], 'Date'[Year] = 2025 )", 0),
 ("Customers LY, Year 2025 (= 2024 customers)", len(y24), "CALCULATE ( [Customers LY], 'Date'[Year] = 2025 )", 0),
 ("Customers YoY %, Year 2025", len(y25) / len(y24) - 1, "CALCULATE ( [Customers YoY %], 'Date'[Year] = 2025 )", 1e-7),
 ("Spend LY, Year 2025 (= 2024 spend)", float(s24["Spend (INR)"].sum()), "CALCULATE ( [Spend LY], 'Date'[Year] = 2025 )", 0.5),
 ("CAC YoY %, Year 2025", K(y25, *S(s25))["CAC"] / K(y24, *S(s24))["CAC"] - 1, "CALCULATE ( [CAC YoY %], 'Date'[Year] = 2025 )", 1e-7),
 ("Customers YTD at 31-Dec-2025", len(y25), "CALCULATE ( [Customers YTD], 'Date'[Date] = DATE ( 2025, 12, 31 ) )", 0),
 ("Customers 3M Rolling, Dec 2025", len(q4), "CALCULATE ( [Customers 3M Rolling], 'Date'[Year] = 2025, 'Date'[Month No] = 12 )", 0),
 ("Target Achievement %, Year 2025", len(y25) / tg25["Target New Customers"].sum(), "CALCULATE ( [Target Achievement %], 'Date'[Year] = 2025 )", 1e-7),
 ("LTV:CAC, Events & Trade Shows", cc["Events & Trade Shows"], "CALCULATE ( [LTV:CAC], Channels[Channel] = \"Events & Trade Shows\" )", 1e-6),
 ("Realised ROI %, Events & Trade Shows", K(ev, *S(sp[sp.Channel == "Events & Trade Shows"]))["Realised ROI %"],
  "CALCULATE ( [Realised ROI %], Channels[Channel] = \"Events & Trade Shows\" )", 1e-7),
 ("CAC, Meta Ads", K(mt, *S(sp[sp.Channel == "Meta Ads"]))["CAC"], "CALCULATE ( [CAC], Channels[Channel] = \"Meta Ads\" )", 1e-4),
 ("Monthly Churn %, Meta Ads", K(mt)["Monthly Churn %"], "CALCULATE ( [Monthly Churn %], Channels[Channel] = \"Meta Ads\" )", 1e-8),
 ("LTV:CAC, CA Partner Referrals", cc["CA Partner Referrals"], "CALCULATE ( [LTV:CAC], Channels[Channel] = \"CA Partner Referrals\" )", 1e-6),
 ("Avg Days to First Invoice, onboarding period", K(ob)["Avg Days to First Invoice"],
  "CALCULATE ( [Avg Days to First Invoice], 'Date'[Onboarding Period] = \"WhatsApp onboarding (Jul 2024+)\" )", 1e-6),
 ("Avg Days to First Invoice, before onboarding", K(pre)["Avg Days to First Invoice"],
  "CALCULATE ( [Avg Days to First Invoice], 'Date'[Onboarding Period] = \"Before onboarding programme\" )", 1e-6),
 ("6-Month Survival %, coupon DIWALI70", K(m[m["Coupon Code"] == "DIWALI70"])["6-Month Survival %"],
  "CALCULATE ( [6-Month Survival %], Customers[Coupon Code] = \"DIWALI70\" )", 1e-7),
 ("6-Month Survival %, activation 0-1 days", K(m[m["Activation Band"] == "1. 0-1 days"])["6-Month Survival %"],
  "CALCULATE ( [6-Month Survival %], Customers[Activation Band] = \"1. 0-1 days\" )", 1e-7),
 ("Revenue to Date, Pro plan", K(m[m.Plan == "Pro"])["Revenue to Date"], "CALCULATE ( [Revenue to Date], Plans[Plan] = \"Pro\" )", 0.01),
 ("Customers, South region", int((m.Region == "South").sum()), "CALCULATE ( [Customers], Geography[Region] = \"South\" )", 0),
 ("Channels with LTV below CAC (calc column)", loss, "COUNTROWS ( FILTER ( Channels, Channels[Channel Status] = \"Loses money (LTV < CAC)\" ) )", 0),
 ("Customers in Pareto class A (calc column)", class_a, "COUNTROWS ( FILTER ( Customers, Customers[Pareto Class] = \"A - Top 80% of revenue\" ) )", 0),
]


def num(v):
    v = float(v)
    if abs(v - round(v)) < 1e-9 and abs(v) >= 1: return str(int(round(v)))
    s = repr(round(v, 10))
    if "e" in s: s = f"{v:.10f}".rstrip("0").rstrip(".")
    return s


u = ["// =====================================================================================",
     f"//  DAX unit tests - {len(TESTS)} tests. Expected values were calculated independently in Python",
     "//  (scripts/04_build_powerbi_files.py) from the Excel workbook. Paste into a new DAX query view",
     "//  tab and click Run: every row should say PASS. Copy the Actual column into the 'Power BI",
     "//  Result' column of the reconciliation table in Chapter 9 of the report.",
     "// =====================================================================================",
     "EVALUATE", "VAR Tests =", "    UNION ("]
u.append(",\n".join(f"        ROW ( \"Test\", \"U{i:02d}\", \"Check\", \"{l}\", \"Expected\", {num(e)}, \"Actual\", {a}, \"Tolerance\", {num(tl) if tl else '0'} )"
                    for i, (l, e, a, tl) in enumerate(TESTS, 1)))
u += ["    )", "RETURN", "    ADDCOLUMNS (", "        Tests,",
      "        \"Result\", IF ( ABS ( [Actual] - [Expected] ) <= [Tolerance], \"PASS\", \"FAIL\" )", "    )", "ORDER BY [Test]"]
(PBI / "05_DAX_Unit_Tests.dax").write_text("\n".join(u) + "\n", encoding="utf-8")
json.dump([{"id": f"U{i:02d}", "check": l, "expected": float(e), "dax": a, "tolerance": float(tl)} for i, (l, e, a, tl) in enumerate(TESTS, 1)],
          open(ROOT / "data/_generated/unit_tests.json", "w"), indent=1)
json.dump([{"name": n, "expr": e, "format": f, "folder": fo, "desc": de} for n, e, f, fo, de in MEASURES],
          open(ROOT / "data/_generated/measures.json", "w"), indent=1, ensure_ascii=False)
print(f"measures {len(MEASURES)} | tests {len(TESTS)} | class A customers {class_a} | loss channels {loss}")
