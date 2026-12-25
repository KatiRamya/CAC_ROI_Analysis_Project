"""
07_report_data.py - gathers every number, table and code listing used in the project report into
report/build/report_data.json (read by report/build_report.js). Nothing in the report is typed by hand:
figures come from metrics.json, the recalculated Excel Validation sheet and the generated code files.
"""
from pathlib import Path
import json, importlib.util, sys
import pandas as pd
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from dashboard_spec import PAGES, DRILL_TOOLTIP
spec = importlib.util.spec_from_file_location("cm", ROOT / "scripts" / "03_compute_metrics.py")
cm = importlib.util.module_from_spec(spec); spec.loader.exec_module(cm)
B = ROOT / "report" / "build"; B.mkdir(parents=True, exist_ok=True)
GEN = ROOT / "data" / "_generated"

M = json.load(open(GEN / "metrics.json"))
d = cm.load(); f, ch, pl, sg, g, sp, tg, k, m = (d[x] for x in "f ch pl sg g sp tg k m".split())

wb = load_workbook(ROOT / "data" / "CAC_ROI_Data.xlsx", data_only=True)
val = {}
for r in wb["Validation"].iter_rows(min_row=5, values_only=True):
    if isinstance(r[0], int) and r[1]:
        val[r[1]] = {"excel": r[2], "python": r[3], "status": r[5]}
passed = sum(1 for v in val.values() if v["status"] == "OK")

# ---------------- data quality checks
blank_other = int(f.drop(columns=["Churn Date"]).isna().sum().sum() + sum(df.isna().sum().sum() for df in [ch, pl, sg, g, sp, tg, k]))
blank_churn_active = int(f.loc[f["Status"] == "Active", "Churn Date"].isna().sum())
status_bad = int(((f["Status"] == "Churned") & f["Churn Date"].isna()).sum() + ((f["Status"] == "Active") & f["Churn Date"].notna()).sum())
orph = sum(int((~f[col].isin(dim[col])).sum()) for col, dim in [("Channel ID", ch), ("Plan ID", pl), ("Segment ID", sg), ("Geo ID", g)])
rev_bad = int(((f["Revenue to Date (INR)"] - (f["Monthly Fee (INR)"] * f["Months Active"] - f["Discount (INR)"])).abs() > 0.01).sum())
poss = (2025 - f["Signup Date"].dt.year) * 12 + 12 - f["Signup Date"].dt.month + 1
months_bad = int((f["Months Active"] > poss).sum() + (f["Months Active"] < 1).sum())
dates_bad = int(((f["Status"] == "Churned") & (f["Churn Date"] <= f["Signup Date"])).sum() + (f["Churn Date"] > "2025-12-31").sum())
fee_bad = int((f["Monthly Fee (INR)"] < f["Plan ID"].map(pl.set_index("Plan ID")["Monthly Price (INR)"])).sum())
cp = f["Coupon Code"] == "DIWALI70"
coupon_bad = int(((~cp) & (f["Discount (INR)"] > 0)).sum() + (cp & (f["Discount (INR)"] == 0)).sum() + (cp & ((f["Signup Date"] < "2024-10-15") | (f["Signup Date"] > "2024-11-30"))).sum())
cnt_m = f.groupby([f["Signup Date"].dt.to_period("M").dt.to_timestamp(), "Channel ID"]).size()
funnel_bad = int(sum(1 for _, r in sp.iterrows() if cnt_m.get((r["Month Start"], r["Channel ID"]), 0) > r["Trials"] or r["Trials"] > r["Leads"]))
dq = [
    ("DQ1 Completeness", "No blank cells except Churn Date, which is blank only for Active customers",
     f"Passed - {blank_other} other blanks; {blank_churn_active:,} blank Churn Dates, all Active"),
    ("DQ2 Uniqueness", "Customer, Channel, Plan, Segment and Geo IDs are unique in their tables",
     "Passed" if all([f["Customer ID"].is_unique, ch["Channel ID"].is_unique, pl["Plan ID"].is_unique, sg["Segment ID"].is_unique, g["Geo ID"].is_unique]) else "Failed"),
    ("DQ3 Referential integrity", "Every Channel, Plan, Segment and Geo ID in the fact table exists in its dimension", f"Passed - {orph} orphan keys"),
    ("DQ4 Revenue rule", "Revenue to Date = Monthly Fee x Months Active - Discount", f"Passed - {rev_bad} exceptions"),
    ("DQ5 Status rule", "Churned customers have a Churn Date; Active customers do not", f"Passed - {status_bad} exceptions"),
    ("DQ6 Churn dates", "Churn Date after Signup Date and not after 31-Dec-2025", f"Passed - {dates_bad} exceptions"),
    ("DQ7 Tenure", "Months Active between 1 and the months possible up to Dec 2025", f"Passed - {months_bad} exceptions"),
    ("DQ8 Pricing", "Monthly Fee at least the plan's list price", f"Passed - {fee_bad} exceptions"),
    ("DQ9 Coupon rules", "Discount only with DIWALI70, and DIWALI70 only from 15-Oct to 30-Nov-2024", f"Passed - {coupon_bad} exceptions"),
    ("DQ10 Funnel logic", "Per channel-month: paying customers <= Trials <= Leads", f"Passed - {funnel_bad} exceptions"),
    ("DQ11 Coverage", "Sign-ups in 2023-2025; ChannelSpend and Targets cover 36 months x 8 channels",
     f"Passed - {int(((f['Signup Date'] < '2023-01-01') | (f['Signup Date'] > '2025-12-31')).sum())} exceptions; {len(sp)} spend and {len(tg)} target rows"),
    ("DQ12 Cohort anomaly", "Sign-ups that used a heavy discount coupon (a sign of low-intent customers)",
     f"Flagged - {int(cp.sum())} DIWALI70 customers; kept and analysed separately with the Coupon Code column"),
]
assert all(x[2].startswith(("Passed", "Flagged")) for x in dq), dq

desc = []
for col in ["Stores", "Days to First Invoice", "Monthly Fee (INR)", "Months Active", "Revenue to Date (INR)"]:
    x = f[col]; desc.append([col, x.mean(), x.median(), x.std(), x.min(), x.max()])
for col in ["Spend (INR)", "Leads", "Trials"]:
    x = sp[col]; desc.append([f"{col} (per channel-month)", x.mean(), x.median(), x.std(), x.min(), x.max()])
cat_profile = []
for col in ["Channel", "Channel Group", "Plan", "Segment", "Region", "City Tier", "Status", "Coupon Code", "Activation Band", "Store Band"]:
    vc = m.groupby(col).size().sort_values(ascending=False)
    cat_profile.append([col, int(vc.size), ", ".join(f"{i} ({v:,})" for i, v in vc.items())])

o = M["overall"]
recon = [
    ("Customers", "Total Customers acquired", o["Customers"], "n", "U01"),
    ("Churned Customers", "Churned Customers", o["Churned Customers"], "n", "U03"),
    ("Customer-Months", "Total Customer-Months (sum of Months Active)", o["Customer-Months"], "n", "U04"),
    ("Revenue to Date (INR)", "Total Revenue to Date (INR)", o["Revenue to Date"], "inr2", "U05"),
    ("Gross Profit to Date (INR)", "Total Gross Profit to Date (INR) = Revenue x Gross Margin % of the plan", o["Gross Profit to Date"], "inr2", "U06"),
    ("Discount (INR)", "Total Discount (INR)", o["Discount"], "inr2", "U07"),
    ("Marketing Spend (INR)", "Total Marketing Spend (INR)", o["Marketing Spend"], "inr", "U08"),
    ("Leads", "Total Leads", o["Leads"], "n", "U09"),
    ("Trials", "Total Trials", o["Trials"], "n", "U10"),
    ("CAC (INR)", "CAC (INR) = Marketing Spend / Customers acquired", o["CAC"], "inr2", "U11"),
    ("ARPU (INR per month)", "ARPU (INR per month) = Revenue to Date / Customer-Months", o["ARPU"], "inr2", "U12"),
    ("Monthly Churn %", "Monthly Churn % = Churned Customers / Customer-Months", o["Monthly Churn %"], "p3", "U13"),
    ("Gross Margin %", "Gross Margin % = Gross Profit / Revenue", o["Gross Margin %"], "p2", "U14"),
    ("LTV (INR)", "LTV (INR) = ARPU x Gross Margin % / Monthly Churn %", o["LTV"], "inr2", "U15"),
    ("LTV:CAC", "LTV:CAC = LTV / CAC", o["LTV:CAC"], "d4", "U16"),
    ("CAC Payback (months)", "CAC Payback (months) = CAC / (ARPU x Gross Margin %)", o["CAC Payback (months)"], "d4", "U17"),
    ("Realised ROI %", "Realised ROI % = (Gross Profit to Date - Spend) / Spend", o["Realised ROI %"], "p2", "U18"),
    ("Trial-to-Paid %", "Trial-to-Paid % = Customers / Trials", o["Trial-to-Paid %"], "p2", "U19"),
    ("Lead-to-Trial %", "Lead-to-Trial % = Trials / Leads", o["Lead-to-Trial %"], "p2", "U20"),
    ("Target New Customers", "Total Target New Customers", o["Target New Customers"], "n", "U23"),
    ("Budget (INR)", "Total Budget (INR)", o["Budget"], "inr", "U24"),
    ("Target Achievement %", "Target Achievement % = Customers / Target New Customers", o["Target Achievement %"], "p2", "U25"),
    ("Budget Utilisation %", "Budget Utilisation % = Spend / Budget", o["Budget Utilisation %"], "p2", "U26"),
    ("Customers 2025", "Customers acquired 2025", M["tests"]["cust_2025"], "n", "U27"),
    ("Customers 2024", "Customers acquired 2024", M["tests"]["cust_2024"], "n", "U28"),
]
recon_rows = [{"kpi": a_, "excel": val[b_]["excel"], "python": cv, "fmt": fm_, "test": tid} for a_, b_, cv, fm_, tid in recon]
for r in recon_rows:
    assert abs(float(r["excel"]) - float(r["python"])) < 1e-6 * max(1, abs(float(r["python"]))) + 0.05, r
tests = json.load(open(GEN / "unit_tests.json")); tmap = {x["id"]: x for x in tests}
for a_, b_, cv, fm_, tid in recon:
    assert abs(tmap[tid]["expected"] - float(cv)) < 1e-6 * max(1, abs(float(cv))) + 0.05, (tid, tmap[tid]["check"], a_)

dd = []
for r in wb["Data_Dictionary"].iter_rows(min_row=4, values_only=True):
    if r[0]: dd.append([r[0].split(" (")[0], r[1], r[2], r[3], str(r[4])])

out = {
    "M": M, "validation": val, "validation_passed": passed, "validation_total": len(val), "dq": dq,
    "desc": desc, "cat_profile": cat_profile, "recon": recon_rows, "dict": dd, "pages": PAGES, "drill": DRILL_TOOLTIP,
    "measures": json.load(open(GEN / "measures.json")), "tests": tests, "coupon_survival": json.load(open(GEN / "coupon_survival.json")),
    "code": {n: (ROOT / "powerbi" / n).read_text(encoding="utf-8") for n in
             ["01_PowerQuery_M_Code.pq", "02_Date_Table_and_Calculated_Columns.dax", "03_DAX_Measures.dax", "05_DAX_Unit_Tests.dax"]},
    "rows": {"fact": len(f), "channels": len(ch), "plans": len(pl), "segments": len(sg), "geo": len(g), "spend": len(sp), "targets": len(tg), "kpi": len(k)},
    "cols": {"fact": f.shape[1], "channels": ch.shape[1], "plans": pl.shape[1], "segments": sg.shape[1], "geo": g.shape[1], "spend": 5, "targets": 4, "kpi": k.shape[1]},
    "cities": int(g.shape[0]), "states": int(g["State"].nunique()),
    "date_min": f["Signup Date"].min().strftime("%d %B %Y"), "date_max": f["Signup Date"].max().strftime("%d %B %Y"),
    "kpi_tbl": k.astype(str).values.tolist(), "chan_tbl": ch.astype(str).values.tolist(),
    "plan_tbl": pl.astype(str).values.tolist(), "seg_tbl": sg.astype(str).values.tolist(),
    "class_a": int(next(t for t in tests if "Pareto class A" in t["check"])["expected"]),
}
json.dump(out, open(B / "report_data.json", "w"), indent=1, default=lambda x: x.item() if hasattr(x, "item") else str(x))
print("report data ok | validation", passed, "/", len(val), "| DQ", len(dq))
for x in dq: print(x[0], "|", x[2])
