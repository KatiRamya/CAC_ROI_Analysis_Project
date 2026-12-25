"""09_verify_all.py - final checks before delivery.
1. Workbook: recalculated with 0 formula errors and every Validation check = OK
2. Unit tests: expected values equal the Python totals and the Excel Validation values
3. Report: TOC / LOF / LOT page numbers match the rendered PDF (verify_pages.py exit code 0)
4. Files: every deliverable exists; every figure PNG opens
"""
from pathlib import Path
import json, subprocess, sys
from openpyxl import load_workbook
from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
RECALC = sys.argv[1] if len(sys.argv) > 1 else None
ok = True


def check(cond, msg):
    global ok
    print(("PASS  " if cond else "FAIL  ") + msg)
    ok &= bool(cond)


# 1 workbook
x = ROOT / "data/CAC_ROI_Data.xlsx"
if RECALC:
    r = json.loads(subprocess.run([sys.executable, RECALC, str(x), "300"], capture_output=True, text=True).stdout)
    check(r.get("status") == "success" and r.get("total_errors") == 0, f"Workbook recalculation: {r.get('total_formulas')} formulas, {r.get('total_errors')} errors")
wb = load_workbook(x, data_only=True)
val = {row[1]: row for row in wb["Validation"].iter_rows(min_row=5, values_only=True) if isinstance(row[0], int)}
check(all(v[5] == "OK" for v in val.values()), f"Validation sheet: {sum(v[5] == 'OK' for v in val.values())}/{len(val)} checks OK")
check(all(n in [t.name for ws in wb for t in ws.tables.values()] for n in
          ["tblCustomers", "tblChannels", "tblPlans", "tblSegments", "tblGeography", "tblChannelSpend", "tblTargets", "tblKPIThresholds"]),
      "All 8 named Excel Tables present")

# 2 unit tests vs Python vs Excel
T = {t["check"]: t for t in json.load(open(ROOT / "data/_generated/unit_tests.json"))}
O = json.load(open(ROOT / "data/_generated/metrics.json"))["overall"]
pairs = [("Customers", "Customers", "Total Customers acquired"), ("Churned Customers", "Churned Customers", "Churned Customers"),
         ("Customer-Months", "Customer-Months", "Total Customer-Months (sum of Months Active)"), ("Revenue to Date", "Revenue to Date", "Total Revenue to Date (INR)"),
         ("Gross Profit to Date", "Gross Profit to Date", "Total Gross Profit to Date (INR) = Revenue x Gross Margin % of the plan"),
         ("Discount Given", "Discount", "Total Discount (INR)"), ("Marketing Spend", "Marketing Spend", "Total Marketing Spend (INR)"),
         ("Leads", "Leads", "Total Leads"), ("Trials", "Trials", "Total Trials"),
         ("CAC", "CAC", "CAC (INR) = Marketing Spend / Customers acquired"), ("ARPU", "ARPU", "ARPU (INR per month) = Revenue to Date / Customer-Months"),
         ("Monthly Churn %", "Monthly Churn %", "Monthly Churn % = Churned Customers / Customer-Months"), ("Gross Margin %", "Gross Margin %", "Gross Margin % = Gross Profit / Revenue"),
         ("LTV", "LTV", "LTV (INR) = ARPU x Gross Margin % / Monthly Churn %"), ("LTV:CAC", "LTV:CAC", "LTV:CAC = LTV / CAC"),
         ("CAC Payback (months)", "CAC Payback (months)", "CAC Payback (months) = CAC / (ARPU x Gross Margin %)"),
         ("Realised ROI %", "Realised ROI %", "Realised ROI % = (Gross Profit to Date - Spend) / Spend"), ("Trial-to-Paid %", "Trial-to-Paid %", "Trial-to-Paid % = Customers / Trials"),
         ("Lead-to-Trial %", "Lead-to-Trial %", "Lead-to-Trial % = Trials / Leads"), ("Target New Customers", "Target New Customers", "Total Target New Customers"),
         ("Budget", "Budget", "Total Budget (INR)"), ("Target Achievement %", "Target Achievement %", "Target Achievement % = Customers / Target New Customers"),
         ("Budget Utilisation %", "Budget Utilisation %", "Budget Utilisation % = Spend / Budget")]
for test, py, xl in pairs:
    e = T[test]["expected"]
    check(abs(e - O[py]) <= 1e-6 * max(1, abs(e)) and abs(e - float(val[xl][2])) <= max(T[test]["tolerance"], 1e-6),
          f"Unit test '{test}': expected {e:,.6g} = Python {O[py]:,.6g} = Excel {float(val[xl][2]):,.6g}")
for test, xl in [("Customers, Year 2025", "Customers acquired 2025"), ("Customers LY, Year 2025 (= 2024 customers)", "Customers acquired 2024"),
                 ("Spend LY, Year 2025 (= 2024 spend)", "Marketing Spend 2024"), ("Customers, South region", "Customers - South region (via Geography lookup)"),
                 ("Revenue to Date, Pro plan", "Revenue to Date - Pro plan customers (via Plans lookup)")]:
    e = T[test]["expected"]
    check(abs(e - float(val[xl][2])) <= max(T[test]["tolerance"], 1e-6), f"Unit test '{test}': expected {e:,.6g} = Excel {float(val[xl][2]):,.6g}")
evr = (float(val["Gross Profit to Date - Events & Trade Shows (CH07)"][2]) - float(val["Spend - Events & Trade Shows (CH07)"][2])) / float(val["Spend - Events & Trade Shows (CH07)"][2])
check(abs(T["Realised ROI %, Events & Trade Shows"]["expected"] - evr) <= 1e-7, f"Unit test 'Realised ROI %, Events & Trade Shows': expected {T['Realised ROI %, Events & Trade Shows']['expected']:.6g} = Excel {evr:.6g}")
dax = (ROOT / "powerbi/05_DAX_Unit_Tests.dax").read_text(encoding="utf-8")
check(dax.count("ROW (") == len(T) >= 20, f"DAX unit-test file contains {dax.count('ROW (')} tests")
meas = (ROOT / "powerbi/04_DAX_Query_View_Create_All_Measures.dax").read_text(encoding="utf-8")
check(30 <= meas.count("MEASURE '_Measures'") <= 40, f"DAX query view script defines {meas.count(chr(39) + '_Measures' + chr(39))} measures")
json.load(open(ROOT / "powerbi/06_CAC_ROI_Theme.json")); check(True, "Theme JSON parses")

# 3 report pages
rc = subprocess.run([sys.executable, str(ROOT / "report/verify_pages.py")], capture_output=True, text=True)
check(rc.returncode == 0, "Report TOC / LOF / LOT page numbers match the rendered PDF: " + rc.stdout.strip())

# 4 files
need = ["report/CAC_ROI_Analysis_Report.docx", "report/CAC_ROI_Analysis_Report.pdf",
        "trainer_plan/Trainer_Plan_10_Days.md", "powerbi/01_PowerQuery_M_Code.pq", "powerbi/02_Date_Table_and_Calculated_Columns.dax",
        "powerbi/03_DAX_Measures.dax", "powerbi/07_Dashboard_Page_Design.md"]
check(all((ROOT / n).exists() for n in need), "All deliverable files present")
pngs = list((ROOT / "eda").glob("*.png")) + list((ROOT / "screens").glob("*.png")) + list((ROOT / "report/figures").glob("*.png"))
bad = [p.name for p in pngs if Image.open(p).size[0] < 500]
check(len(pngs) == 19 and not bad, f"{len(pngs)} figure PNGs open correctly")
print("\nALL CHECKS PASSED" if ok else "\nSOME CHECKS FAILED")
sys.exit(0 if ok else 1)
