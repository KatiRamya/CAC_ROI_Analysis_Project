"""
06_diagrams_and_mockups.py - CRISP-DM, workflow, star schema and wireframe diagrams (report/figures),
5 Power BI-style page mock-ups (screens) and powerbi/07_Dashboard_Page_Design.md
"""
from pathlib import Path
import importlib.util, sys, json
import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from chart_style import *  # noqa: F401,F403
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from matplotlib.patches import FancyBboxPatch, Circle, FancyArrowPatch
from dashboard_spec import PAGES, DRILL_TOOLTIP

spec = importlib.util.spec_from_file_location("cm", ROOT / "scripts" / "03_compute_metrics.py")
cm = importlib.util.module_from_spec(spec); spec.loader.exec_module(cm)
FIG = ROOT / "report" / "figures"; FIG.mkdir(parents=True, exist_ok=True)
SCR = ROOT / "screens"; SCR.mkdir(exist_ok=True)
d = cm.load(); m, sp, tg = d["m"], d["sp"], d["tg"]; K = cm.kpis
M = json.load(open(ROOT / "data/_generated/metrics.json"))
T = json.load(open(ROOT / "data/_generated/unit_tests.json"))
NM = len(json.load(open(ROOT / "data/_generated/measures.json")))
VAL = json.load(open(ROOT / "data/_generated/validation_python_values.json")); NV = len(VAL)
O = M["overall"]
SHORT = {"Google Search": "Google", "Meta Ads": "Meta", "YouTube Ads": "YouTube", "Field Sales": "Field Sales", "CA Partner Referrals": "CA Partners",
         "Customer Referrals": "Cust. Referrals", "Events & Trade Shows": "Events", "Organic / SEO": "Organic"}


# =============================================================== Fig 3.1 CRISP-DM
fig = plt.figure(figsize=(8.2, 5.6)); ax = fig.add_axes([0, 0, 1, 1]); ax.axis("off"); ax.set_xlim(0, 1); ax.set_ylim(0, 1)
phases = [("1. Business\nUnderstanding", "8 business questions,\nKPIs, stakeholders"),
          ("2. Data\nUnderstanding", "Data dictionary,\n12 quality checks, stats"),
          ("3. Data\nPreparation", "Power Query: types, margin\nmerge, bands, survival flag"),
          ("4. Modelling", f"Star schema, Date table,\n{NM} DAX measures"),
          ("5. Evaluation", f"{NV} Excel checks,\n{len(T)} DAX unit tests"),
          ("6. Deployment", "5-page Power BI\ndashboard + report")]
cx, cy, R = 0.5, 0.47, 0.33
ax.add_patch(Circle((cx, cy), 0.115, fc="#EEF5FD", ec=S[0], lw=1.5))
ax.text(cx, cy + 0.02, "Customer and\nspend data", ha="center", va="center", fontsize=10, fontweight="bold", color=NAVY)
ax.text(cx, cy - 0.055, f"{O['Customers']:,} customers, 2023-2025", ha="center", va="center", fontsize=7.6, color=INK2)
pos = [(cx + R * np.cos(np.deg2rad(90 - i * 60)) * 1.18, cy + R * np.sin(np.deg2rad(90 - i * 60))) for i in range(6)]
for i in range(6):
    ax.add_patch(FancyArrowPatch(pos[i], pos[(i + 1) % 6], connectionstyle="arc3,rad=-0.25", arrowstyle="-|>", mutation_scale=12,
                                 color=MUTED, lw=1.4, shrinkA=48, shrinkB=48))
for i, ((h, sub), (x, y)) in enumerate(zip(phases, pos)):
    ax.add_patch(FancyBboxPatch((x - 0.12, y - 0.075), 0.24, 0.15, boxstyle="round,pad=0,rounding_size=0.015",
                                fc=S[0] if i in (0, 5) else "white", ec=S[0], lw=1.4))
    ax.text(x, y + 0.028, h, ha="center", va="center", fontsize=9, fontweight="bold", color="white" if i in (0, 5) else NAVY)
    ax.text(x, y - 0.042, sub, ha="center", va="center", fontsize=7.3, color="white" if i in (0, 5) else INK2)
ax.text(0.5, 0.965, "CRISP-DM phases mapped to this project", ha="center", fontsize=12, fontweight="bold", color=INK)
ax.text(0.5, 0.925, "Arrows show the usual order; findings in later phases often send the team back to an earlier one", ha="center", fontsize=8.3, color=INK2)
fig.savefig(FIG / "fig3_1_crisp_dm.png"); plt.close(fig)

# =============================================================== Fig 3.2 Workflow
fig = plt.figure(figsize=(8.6, 3.6)); ax = fig.add_axes([0, 0, 1, 1]); ax.axis("off"); ax.set_xlim(0, 1); ax.set_ylim(0, 1)
steps = [("Python generator", "01_generate_data.py\nseed 2030, 8 patterns"), ("Excel workbook", f"8 Excel Tables\nREADME, Dictionary,\nValidation ({NV} checks)"),
         ("Power Query", "FilePath parameter\ntypes, margin\nmerge, bands"), ("Data model", "Star schema\nDate table\n4 calc. columns"),
         ("DAX measures", f"{NM} measures,\n6 display folders\n{len(T)} unit tests"), ("Power BI report", "5 pages + drill-\nthrough + tooltip\npage")]
n = len(steps); bw = 0.148; gap = (1 - 0.03 - n * bw) / (n - 1)
for i, (h, sub) in enumerate(steps):
    x = 0.015 + i * (bw + gap)
    ax.add_patch(FancyBboxPatch((x, 0.36), bw, 0.36, boxstyle="round,pad=0,rounding_size=0.02", fc="white", ec=S[0], lw=1.4))
    ax.add_patch(FancyBboxPatch((x, 0.62), bw, 0.10, boxstyle="round,pad=0,rounding_size=0.02", fc=S[0], ec=S[0], lw=1.4))
    ax.text(x + bw / 2, 0.67, h, ha="center", va="center", fontsize=7.8, fontweight="bold", color="white")
    ax.text(x + bw / 2, 0.48, sub, ha="center", va="center", fontsize=7.2, color=INK)
    if i < n - 1: ax.annotate("", xy=(x + bw + gap - 0.004, 0.54), xytext=(x + bw + 0.004, 0.54), arrowprops=dict(arrowstyle="-|>", color=INK2, lw=1.2))
ax.add_patch(FancyBboxPatch((0.02, 0.08), 0.96, 0.15, boxstyle="round,pad=0,rounding_size=0.02", fc="#FDF2E9", ec=S[1], lw=1))
ax.text(0.5, 0.155, "Validation loop: Excel control totals  =  Python (03_compute_metrics.py)  =  Power BI (DAX unit tests)  ->  reconciliation table in Chapter 9",
        ha="center", va="center", fontsize=8.2, color=INK)
ax.text(0.5, 0.9, "Project workflow: from raw customer data to a validated dashboard", ha="center", fontsize=12, fontweight="bold", color=INK)
fig.savefig(FIG / "fig3_2_workflow.png"); plt.close(fig)

# =============================================================== Fig 6.1 Star schema
fig = plt.figure(figsize=(8.6, 6.4)); ax = fig.add_axes([0, 0, 1, 1]); ax.axis("off"); ax.set_xlim(0, 1); ax.set_ylim(0, 1.04)


def table_box(x, y, w, title, cols, fc_head=S[0], dashed=False):
    h = 0.045 + 0.026 * len(cols)
    ax.add_patch(FancyBboxPatch((x, y - h), w, h, boxstyle="round,pad=0,rounding_size=0.01", fc="white", ec=fc_head, lw=1.3, ls="--" if dashed else "-"))
    ax.add_patch(FancyBboxPatch((x, y - 0.042), w, 0.042, boxstyle="round,pad=0,rounding_size=0.01", fc=fc_head, ec=fc_head))
    ax.text(x + 0.01, y - 0.021, title, va="center", fontsize=8.4, fontweight="bold", color="white")
    for i, col in enumerate(cols):
        ax.text(x + 0.012, y - 0.058 - i * 0.026, col, va="center", fontsize=6.9, color=NAVY if ("(PK)" in col or "(FK" in col) else INK)
    return (x, y - h, w, h)


fx = table_box(0.335, 0.93, 0.33, f"Customers (fact, {len(d['f']):,} rows)",
               ["Customer ID (PK)", "Signup Date (FK -> Date)", "Channel ID (FK)", "Plan ID (FK)", "Segment ID (FK)", "Geo ID (FK)",
                "Coupon Code, Stores", "Days to First Invoice", "Monthly Fee (INR), Discount (INR)", "Months Active, Status, Churn Date",
                "Revenue to Date (INR)", "Gross Profit to Date*, Is Churned*", "Activation / Tenure / Store Band*", "6M Survival*",
                "Revenue Rank**, Pareto Class**"], fc_head=NAVY)
cb = table_box(0.02, 0.98, 0.27, f"Channels ({len(d['ch'])} rows)", ["Channel ID (PK)", "Channel, Channel Group", "Cost Model, Paid Media",
                                                                   "Channel LTV:CAC**, Status**"])
chb = table_box(0.02, 0.74, 0.27, f"Plans ({len(d['pl'])} rows)", ["Plan ID (PK)", "Plan, Monthly Price", "Extra Store Price", "Gross Margin %, Stores Included"])
pb = table_box(0.02, 0.50, 0.27, f"Segments ({len(d['sg'])} rows)", ["Segment ID (PK)", "Segment", "Typical Business"])
gb = table_box(0.71, 0.98, 0.27, f"Geography ({len(d['g'])} rows)", ["Geo ID (PK)", "City, State, Region", "City Tier, Location*", "Latitude, Longitude"])
db = table_box(0.71, 0.74, 0.27, "Date (DAX table, 1,096 rows)", ["Date (PK)", "Year, Quarter, Month, Month No", "Month Year, Year Month No", "Season, Onboarding Period"], fc_head=S[2])
tgb = table_box(0.19, 0.27, 0.225, f"ChannelSpend ({len(sp)} rows)", ["Month Start, Channel ID", "Spend (INR)", "Leads, Trials"], fc_head="#7F8C8D", dashed=True)
tgb2 = table_box(0.43, 0.27, 0.17, f"Targets ({len(tg)} rows)", ["Month Start, Channel ID", "Target New Customers", "Budget (INR)"], fc_head="#7F8C8D", dashed=True)
kpb = table_box(0.62, 0.27, 0.16, f"KPIThresholds ({len(d['k'])})", ["KPI, Direction", "Good / Warning", "Basis"], fc_head="#7F8C8D", dashed=True)
fl, fr = 0.335, 0.665
for (bx, by, bw, bh), side, yy in [(cb, "L", 0.88), (chb, "L", 0.66), (pb, "L", 0.46), (gb, "R", 0.88), (db, "R", 0.62)]:
    x0 = bx + bw if side == "L" else bx; x1 = fl if side == "L" else fr; y1 = min(max(yy, fx[1] + 0.03), 0.90)
    ax.annotate("", xy=(x1, y1), xytext=(x0, by + bh / 2), arrowprops=dict(arrowstyle="-", color=INK2, lw=1.1))
    ax.text(x0 + (0.008 if side == "L" else -0.008), by + bh / 2 + 0.012, "1", fontsize=8, color=INK2, ha="left" if side == "L" else "right")
    ax.text(x1 + (-0.012 if side == "L" else 0.006), y1 + 0.01, "*", fontsize=10, color=INK2)
ax.text(0.40, 0.282, "TREATAS (Channel ID, Month Start)", fontsize=7, color=INK2, ha="center")
ax.text(0.5, 0.06, "Solid lines: one-to-many relationships (1 = one side, * = many side), single direction, all active.\n"
        "Dashed tables have no relationship: ChannelSpend and Targets are reached with TREATAS, KPIThresholds with LOOKUPVALUE.\n"
        "*  = column added in Power Query     ** = DAX calculated column", ha="center", fontsize=7.8, color=INK2)
ax.text(0.5, 1.03, "Star schema: Customers at the centre of five dimensions", ha="center", va="top", fontsize=12, fontweight="bold", color=INK)
fig.savefig(FIG / "fig6_1_star_schema.png"); plt.close(fig)

# =============================================================== mock-up helpers
PW, PH = 13.33, 7.5


def page(title, n, slicers):
    fig = plt.figure(figsize=(PW, PH), facecolor="#F4F6F9")
    bg = fig.add_axes([0, 0, 1, 1]); bg.axis("off"); bg.set_xlim(0, 1); bg.set_ylim(0, 1)
    bg.add_patch(plt.Rectangle((0, 0.925), 1, 0.075, color=NAVY))
    bg.text(0.015, 0.962, title, color="white", fontsize=15, fontweight="bold", va="center")
    bg.text(0.015, 0.937, f"Khata Cloud  |  Page {n} of 5", color="#C9D6EA", fontsize=8.5, va="center")
    x = 0.985
    for s in reversed(slicers):
        w = 0.012 + 0.0065 * len(s); x -= w
        bg.add_patch(FancyBboxPatch((x, 0.943), w, 0.038, boxstyle="round,pad=0,rounding_size=0.006", fc="white", ec="white"))
        bg.text(x + w / 2, 0.962, s + "  ▾", ha="center", va="center", fontsize=8, color=INK); x -= 0.008
    return fig, bg


def panel(fig, bg, x, y, w, h, title, pad=(0.035, 0.06, 0.012, 0.05)):
    bg.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0,rounding_size=0.006", fc="white", ec="#E1E4E8", lw=1))
    bg.text(x + 0.008, y + h - 0.022, title, fontsize=9.5, fontweight="bold", color=INK, va="center")
    l, b, r, tp = pad
    ax = fig.add_axes([x + l, y + b, w - l - r, h - b - tp]); ax.tick_params(labelsize=7.5)
    return ax


def card(bg, x, y, w, h, label, value, sub=None, subcol=INK2, valcol=NAVY):
    bg.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0,rounding_size=0.006", fc="white", ec="#E1E4E8", lw=1))
    bg.text(x + 0.01, y + h - 0.025, label, fontsize=8.5, color=INK2, va="center")
    bg.text(x + 0.01, y + h * 0.42, value, fontsize=17, color=valcol, va="center", fontweight="bold")
    if sub: bg.text(x + 0.01, y + 0.018, sub, fontsize=7.8, color=subcol, va="center")


def lc_col(v): return GOOD if v >= 3 else (WARN if v >= 1 else BAD)
def pb_col(v): return GOOD if v <= 12 else (WARN if v <= 24 else BAD)
def ach_col(v): return GOOD if v >= 1 else (WARN if v >= 0.9 else BAD)
def bud_col(v): return GOOD if abs(v - 1) <= 0.05 else (WARN if abs(v - 1) <= 0.10 else BAD)
def arrow(v): return ("▲ " if v >= 0 else "▼ ") + f"{abs(v):.1%} vs last year"


def months_axis(ax):
    ax.xaxis.set_major_locator(mdates.MonthLocator(bymonth=[1, 7])); ax.xaxis.set_major_formatter(mdates.DateFormatter("%b %y")); ax.tick_params(axis="x", labelsize=6.8)


def hbar(ax, labels, vals, fmt, colors=None, xmax=1.3):
    ax.barh(labels, vals, color=colors or S[0], height=0.6)
    span = max(abs(min(vals)), max(vals))
    for i, v in enumerate(vals): ax.text(max(v, 0) + span * 0.02, i, fmt(v), va="center", fontsize=7.2, color=BAD if v < 0 else INK)
    ax.set_xlim(min(0, min(vals) * 1.8), max(vals) * xmax); ax.grid(False); ax.set_xticks([]); ax.spines["bottom"].set_visible(False)


y25, y24 = m[m.Year == 2025], m[m.Year == 2024]
S_ = lambda q: (q["Spend (INR)"].sum(), q["Trials"].sum(), q["Leads"].sum())  # noqa: E731
k25, k24 = K(y25, *S_(sp[sp.Year == 2025])), K(y24, *S_(sp[sp.Year == 2024]))
MONS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def table(bg, x0, ytop, hdr, xs, rows, colors=None, dy=0.037, fs=7.8):
    for h_, x_ in zip(hdr, xs): bg.text(x_, ytop, h_, fontsize=8, fontweight="bold", color=INK2)
    bg.plot([x0, 0.98], [ytop - 0.012, ytop - 0.012], color="#C9CED6", lw=0.8)
    for i, r_ in enumerate(rows):
        yy = ytop - 0.037 - i * dy
        for j, (v_, x_) in enumerate(zip(r_, xs)):
            bg.text(x_, yy, v_, fontsize=fs, color=(colors[i][j] if colors else INK), va="center")


# ---------------------------------------------------------------- Page 1
fig, bg = page("Acquisition and ROI | 2025", 1, ["Year: 2025", "Channel: All", "Plan: All", "Region: All"])
cards = [("Customers", f"{k25['Customers']:,}", arrow(k25["Customers"] / k24["Customers"] - 1), GOOD, NAVY),
         ("Marketing Spend", inr(k25["Marketing Spend"]), arrow(k25["Marketing Spend"] / k24["Marketing Spend"] - 1), INK2, NAVY),
         ("CAC", f"₹{k25['CAC']:,.0f}", f"Last year ₹{k24['CAC']:,.0f}", INK2, NAVY),
         ("LTV:CAC", f"{k25['LTV:CAC']:.2f}x", f"Last year {k24['LTV:CAC']:.2f}x", INK2, lc_col(k25["LTV:CAC"])),
         ("CAC Payback (months)", f"{k25['CAC Payback (months)']:.1f}", f"Last year {k24['CAC Payback (months)']:.1f}", INK2, pb_col(k25["CAC Payback (months)"])),
         ("Realised ROI %", f"{k25['Realised ROI %']:+.1%}", "2025 sign-ups, revenue to date", INK2, BAD if k25["Realised ROI %"] < 0 else GOOD)]
cw = (0.97 - 5 * 0.008) / 6
for i, (lab, val, sub, sc, vc) in enumerate(cards):
    card(bg, 0.015 + i * (cw + 0.008), 0.775, cw, 0.115, lab, val, sub, sc, vc)
ax = panel(fig, bg, 0.015, 0.40, 0.49, 0.36, "New customers vs target by month (2025)")
cmn = [M["year_month"][f"2025-{mo:02d}"]["Customers"] for mo in range(1, 13)]; tmn = [M["target_by_month"][f"2025-{mo:02d}"]["target"] for mo in range(1, 13)]
ax.bar(range(1, 13), cmn, color=S[0], width=0.62, label="Customers"); ax.plot(range(1, 13), tmn, color=S[1], marker="o", ms=3.5, lw=1.6, label="Target New Customers")
ax.set_xticks(range(1, 13), MONS); ax.legend(loc="upper right", fontsize=7.5, ncol=2); ax.grid(axis="x", visible=False); ax.set_ylim(0, max(cmn + tmn) * 1.25)
ax = panel(fig, bg, 0.515, 0.40, 0.47, 0.36, "CAC by month (2025)")
cc_ = [M["year_month"][f"2025-{mo:02d}"]["CAC"] for mo in range(1, 13)]
ax.plot(range(1, 13), cc_, color=S[0], lw=1.8, marker="o", ms=3.5); ax.set_xticks(range(1, 13), MONS)
ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"₹{v/1000:.1f}K")); ax.set_ylim(0, max(cc_) * 1.25)
ax = panel(fig, bg, 0.015, 0.02, 0.36, 0.365, "Marketing spend by channel (2025)", pad=(0.0, 0.02, 0.15, 0.05))
s25 = sp[sp.Year == 2025].groupby("Channel")["Spend (INR)"].sum().sort_values(ascending=False)
wedges, _ = ax.pie(s25, colors=S[:len(s25)], startangle=90, counterclock=False, wedgeprops=dict(width=0.38, edgecolor="white", linewidth=2))
ax.text(0, 0, inr(s25.sum()), ha="center", va="center", fontsize=10, fontweight="bold", color=NAVY)
ax.legend(wedges, [f"{SHORT[n_]} ({v/s25.sum():.0%})" for n_, v in s25.items()], loc="center left", bbox_to_anchor=(0.92, 0.5), fontsize=7.4)
ax = panel(fig, bg, 0.385, 0.02, 0.29, 0.365, "Customers by year (Year slicer: None)")
yv = [M["by_year"][y]["Customers"] for y in ["2023", "2024", "2025"]]
ax.bar(range(3), yv, 0.55, color=S[0])
for i, v in enumerate(yv): ax.text(i, v * 1.02, f"{v:,}", ha="center", fontsize=7.4)
ax.set_xticks(range(3), ["2023", "2024", "2025"]); ax.grid(axis="x", visible=False); ax.set_ylim(0, max(yv) * 1.18)
ax = panel(fig, bg, 0.685, 0.02, 0.30, 0.365, "Marketing spend by year (Year slicer: None)")
sv = [M["by_year"][y]["Marketing Spend"] for y in ["2023", "2024", "2025"]]
ax.bar(range(3), sv, 0.55, color=S[1])
for i, v in enumerate(sv): ax.text(i, v * 1.02, inr(v, 2), ha="center", fontsize=7.2)
ax.set_xticks(range(3), ["2023", "2024", "2025"]); ax.yaxis.set_major_formatter(inr_axis(1)); ax.grid(axis="x", visible=False); ax.set_ylim(0, max(sv) * 1.18)
fig.savefig(SCR / "page1_executive_overview.png", facecolor=fig.get_facecolor()); plt.close(fig)

# ---------------------------------------------------------------- Page 2
fig, bg = page("Channel Economics | 2023 - 2025", 2, ["Year: All", "Channel: All", "Plan: All", "Region: All"])
cd = pd.DataFrame(M["by_channel"]).T
o1 = cd.sort_values("LTV:CAC")
ax = panel(fig, bg, 0.015, 0.50, 0.30, 0.405, "LTV:CAC by channel (lines at 1x and 3x)", pad=(0.08, 0.02, 0.01, 0.05))
hbar(ax, [SHORT[i] for i in o1.index], o1["LTV:CAC"].astype(float).tolist(), lambda v: f"{v:.1f}x", colors=[lc_col(v) for v in o1["LTV:CAC"].astype(float)], xmax=1.2)
ax.axvline(1, color=BAD, ls="--", lw=1); ax.axvline(3, color=INK2, ls=":", lw=1)
ax = panel(fig, bg, 0.325, 0.50, 0.33, 0.405, "CAC vs monthly churn (size = customers)", pad=(0.05, 0.07, 0.015, 0.05))
for c, r_ in cd.iterrows():
    ax.scatter(r_["CAC"], r_["Monthly Churn %"], s=r_["Customers"] / 8, color=lc_col(r_["LTV:CAC"]), alpha=0.8, edgecolor="white")
    if c in ("Meta Ads", "Events & Trade Shows", "CA Partner Referrals", "Google Search"):
        ax.text(r_["CAC"] + 500, r_["Monthly Churn %"] + 0.003, SHORT[c], fontsize=7)
ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: f"₹{v/1000:.0f}K")); ax.yaxis.set_major_formatter(pct_axis(0)); ax.set_ylim(0, cd["Monthly Churn %"].max() * 1.3)
ax.set_xlim(0, cd["CAC"].max() * 1.2)
o3 = cd.sort_values("CAC Payback (months)", ascending=False)
ax = panel(fig, bg, 0.665, 0.50, 0.32, 0.405, "CAC payback (months) by channel", pad=(0.08, 0.02, 0.01, 0.05))
hbar(ax, [SHORT[i] for i in o3.index], o3["CAC Payback (months)"].astype(float).tolist(), lambda v: f"{v:.1f}", colors=[pb_col(v) for v in o3["CAC Payback (months)"].astype(float)])
bg.add_patch(FancyBboxPatch((0.015, 0.02), 0.97, 0.465, boxstyle="round,pad=0,rounding_size=0.006", fc="white", ec="#E1E4E8"))
bg.text(0.023, 0.462, "Channel scorecard (sorted by Channel LTV:CAC Rank)", fontsize=9.5, fontweight="bold", color=INK, va="center")
sc = cd.sort_values("LTV:CAC", ascending=False)
rows, cols = [], []
for i, (nm, r_) in enumerate(sc.iterrows()):
    rows.append([str(i + 1), nm, f"{int(r_['Customers']):,}", inr(r_["Marketing Spend"]), f"₹{r_['CAC']:,.0f}", f"{r_['Trial-to-Paid %']:.1%}", f"{r_['Monthly Churn %']:.2%}",
                 f"₹{r_['LTV']:,.0f}", f"{r_['LTV:CAC']:.1f}x", f"{r_['Realised ROI %']:+.0%}"])
    cols.append([INK] * 8 + [lc_col(r_["LTV:CAC"]), BAD if r_["Realised ROI %"] < 0 else INK])
table(bg, 0.023, 0.43, ["Rank", "Channel", "Customers", "Spend", "CAC", "Trial-to-Paid", "Churn / month", "LTV", "LTV:CAC", "Realised ROI"],
      [0.023, 0.06, 0.25, 0.33, 0.42, 0.50, 0.59, 0.69, 0.78, 0.87], rows, cols, dy=0.046)
fig.savefig(SCR / "page2_channel_economics.png", facecolor=fig.get_facecolor()); plt.close(fig)

# ---------------------------------------------------------------- Page 3
fig, bg = page("Activation and Retention | 2023 - 2025", 3, ["Year: All", "Channel: All", "Plan: All", "Region: All", "Onboarding: All"])
for i, (lab, val) in enumerate([("Avg Days to First Invoice", f"{O['Avg Days to First Invoice']:.1f}"), ("6-Month Survival %", f"{O['6-Month Survival %']:.1%}"),
                                ("Monthly Churn %", f"{O['Monthly Churn %']:.2%}"), ("Active Customers", f"{O['Active Customers']:,}")]):
    card(bg, 0.015 + i * 0.245, 0.785, 0.237, 0.105, lab, val)
bs = M["activation"]["band_survival"]; bands = sorted(bs)
ax = panel(fig, bg, 0.015, 0.40, 0.31, 0.37, "6-month survival by activation band", pad=(0.04, 0.08, 0.012, 0.06))
ax.bar(range(len(bands)), [bs[b] for b in bands], 0.6, color=[S[0] if bs[b] >= 0.75 else (WARN if bs[b] >= 0.55 else BAD) for b in bands])
for i, b in enumerate(bands): ax.text(i, bs[b] + 0.02, f"{bs[b]:.0%}", ha="center", fontsize=7)
ax.set_xticks(range(len(bands)), [b.split(". ")[1] for b in bands], fontsize=6.6); ax.yaxis.set_major_formatter(pct_axis()); ax.set_ylim(0, 1.1); ax.grid(axis="x", visible=False)
oq = M["onboarding_quarter"]; qs = sorted(oq)
ax = panel(fig, bg, 0.335, 0.40, 0.31, 0.37, "Avg days to first invoice by quarter", pad=(0.04, 0.08, 0.012, 0.06))
avgq = [m[(m["Coupon Code"] == "No coupon") & (m["Signup Date"].dt.to_period("Q").astype(str) == q)]["Days to First Invoice"].mean() for q in qs]
ax.plot(range(len(qs)), avgq, color=S[0], marker="o", ms=3, lw=1.6); ax.axvline(qs.index("2024Q3") - 0.5, color=INK2, ls="--", lw=1)
ax.set_xticks(range(len(qs)), [q[2:].replace("Q", " Q") for q in qs], fontsize=6.2, rotation=45); ax.set_ylim(0, max(avgq) * 1.25)
ob = M["onboarding"]
ax = panel(fig, bg, 0.655, 0.40, 0.33, 0.37, "Monthly churn: before vs after onboarding", pad=(0.04, 0.08, 0.012, 0.06))
vals = [ob["before"]["Monthly Churn %"], ob["after"]["Monthly Churn %"]]
ax.bar([0, 1], vals, 0.55, color=[MUTED, S[0]])
for i, v in enumerate(vals): ax.text(i, v * 1.03, f"{v:.2%}", ha="center", fontsize=8)
ax.set_xticks([0, 1], ["Jul 2023 - Jun 2024", "Jul 2024 - Jun 2025"], fontsize=7.2); ax.set_yticks([]); ax.grid(False); ax.spines["left"].set_visible(False); ax.set_ylim(0, max(vals) * 1.25)
bg.add_patch(FancyBboxPatch((0.015, 0.02), 0.97, 0.365, boxstyle="round,pad=0,rounding_size=0.006", fc="white", ec="#E1E4E8"))
bg.text(0.023, 0.362, "Matrix: segment", fontsize=9.5, fontweight="bold", color=INK, va="center")
sgd = pd.DataFrame(M["by_segment"]).T.sort_values("Monthly Churn %", ascending=False)
rows = [[nm, f"{int(r_['Customers']):,}", f"{r_['Monthly Churn %']:.2%}", f"{r_['6-Month Survival %']:.1%}", f"₹{r_['ARPU']:,.0f}", f"₹{r_['LTV']:,.0f}",
         f"{r_['Avg Days to First Invoice']:.1f}"] for nm, r_ in sgd.iterrows()]
table(bg, 0.023, 0.33, ["Segment", "Customers", "Monthly Churn %", "6-Month Survival %", "ARPU", "LTV", "Avg Days to First Invoice"],
      [0.025, 0.25, 0.35, 0.48, 0.62, 0.71, 0.81], rows, dy=0.045)
mx = float(sgd["Monthly Churn %"].max())
for i, (nm, r_) in enumerate(sgd.iterrows()):
    bg.add_patch(plt.Rectangle((0.405, 0.33 - 0.037 - i * 0.045 - 0.007), 0.06 * float(r_["Monthly Churn %"]) / mx, 0.014, color="#FBD3C2", zorder=0))
fig.savefig(SCR / "page3_activation_retention.png", facecolor=fig.get_facecolor()); plt.close(fig)

# ---------------------------------------------------------------- Page 4
fig, bg = page("Revenue Concentration and Plans | 2023 - 2025", 4, ["Year: All", "Channel: All", "Plan: All", "Region: All", "Pareto Class: All"])
pa = M["pareto"]; cum = np.array(pa["cum"]); xs_ = np.linspace(0, 1, len(cum))
ax = panel(fig, bg, 0.015, 0.50, 0.40, 0.405, "Pareto: cumulative % of revenue by customer rank", pad=(0.05, 0.07, 0.015, 0.05))
ax.plot(xs_ * pa["customers"], cum, color=S[0], lw=1.8); ax.axvline(pa["top20_n"], color=INK2, ls="--", lw=0.8); ax.axhline(0.8, color=INK2, ls=":", lw=0.8)
ax.yaxis.set_major_formatter(pct_axis()); ax.set_ylim(0, 1.02); ax.set_xlabel("Customer rank (by revenue to date)", fontsize=7.5)
ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v:,.0f}"))
ax.text(pa["top20_n"] + 250, pa["top20_share"] - 0.22, f"top 20% ({pa['top20_n']:,} customers)\n= {pa['top20_share']:.0%} of revenue", fontsize=7.5)
bp = M["by_plan"]; pl_ = ["Starter", "Growth", "Pro"]
ax = panel(fig, bg, 0.425, 0.50, 0.28, 0.405, "Revenue to date by plan", pad=(0.06, 0.02, 0.01, 0.05))
hbar(ax, pl_[::-1], [bp[p_]["Revenue to Date"] for p_ in pl_[::-1]], lambda v: inr(v, 2), xmax=1.35)
ax = panel(fig, bg, 0.715, 0.50, 0.27, 0.405, "Customers by Pareto class", pad=(0.0, 0.02, 0.0, 0.06))
rv_ = m["Revenue to Date (INR)"].sort_values(ascending=False); cs_ = rv_.cumsum() / rv_.sum()
cs_ = cs_.groupby(rv_.values).transform("max")  # ties share the class, as in the DAX calculated column
cls = pd.Series(np.where(cs_ <= 0.8, "A", np.where(cs_ <= 0.95, "B", "C"))).value_counts().reindex(["A", "B", "C"])
wedges, _ = ax.pie(cls, colors=[S[0], S[3], MUTED], startangle=90, counterclock=False, wedgeprops=dict(width=0.38, edgecolor="white", linewidth=2))
ax.legend(wedges, [f"{k_} ({v_:,} customers)" for k_, v_ in cls.items()], loc="lower center", bbox_to_anchor=(0.5, -0.12), fontsize=7.2, ncol=1)
bg.add_patch(FancyBboxPatch((0.015, 0.02), 0.97, 0.465, boxstyle="round,pad=0,rounding_size=0.006", fc="white", ec="#E1E4E8"))
bg.text(0.023, 0.462, "Top 10 customers by revenue to date (drill-through source: Customer Details)", fontsize=9.5, fontweight="bold", color=INK, va="center")
top = m.sort_values(["Revenue to Date (INR)", "Customer ID"], ascending=[False, True]).head(10)
rows = [[r_["Customer ID"], r_["Channel"], r_["Plan"], r_["Segment"], r_["City"], str(r_["Stores"]), f"{r_['Months Active']}", inr(r_["Revenue to Date (INR)"], 2), r_["Status"]]
        for _, r_ in top.iterrows()]
table(bg, 0.023, 0.43, ["Customer ID", "Channel", "Plan", "Segment", "City", "Stores", "Months", "Revenue to Date", "Status"],
      [0.023, 0.11, 0.26, 0.32, 0.50, 0.60, 0.66, 0.73, 0.86], rows)
fig.savefig(SCR / "page4_revenue_plans.png", facecolor=fig.get_facecolor()); plt.close(fig)

# ---------------------------------------------------------------- Page 5
fig, bg = page("Targets, Cities and Coupons | 2023 - 2025", 5, ["Year: All", "Channel: All", "Plan: All", "Region: All", "Coupon: All"])
cpk = M["coupon"]
for i, (lab, val, col) in enumerate([("Target Achievement %", f"{O['Target Achievement %']:.1%}", ach_col(O["Target Achievement %"])),
                                     ("Budget Utilisation %", f"{O['Budget Utilisation %']:.1%}", bud_col(O["Budget Utilisation %"])),
                                     ("Discount Given", inr(O["Discount"]), NAVY), ("Coupon Customers (DIWALI70)", f"{cpk['customers']:,}", NAVY)]):
    card(bg, 0.015 + i * 0.245, 0.785, 0.237, 0.105, lab, val, None, INK2, col)
ax = panel(fig, bg, 0.015, 0.02, 0.30, 0.75, "Map: customers (size) and monthly churn (colour)", pad=(0.01, 0.01, 0.01, 0.05))
cty = m.groupby(["City", "Latitude", "Longitude"]).apply(lambda g: pd.Series({"n": len(g), "c": K(g)["Monthly Churn %"]})).reset_index(); ax.set_facecolor("#EEF3F8")
ax.scatter(cty.Longitude, cty.Latitude, s=cty.n / cty.n.max() * 700, c=[GOOD if v <= 0.035 else (WARN if v <= 0.045 else BAD) for v in cty.c], alpha=0.8, edgecolor="white", lw=0.8)
for _, r_ in cty[cty.City.isin(["Delhi", "Mumbai", "Bengaluru", "Kolkata", "Pune", "Guwahati", "Ahmedabad"])].iterrows():
    ax.text(r_.Longitude + 0.9, r_.Latitude, r_.City, fontsize=7, color=INK, va="center")
ax.set_xlim(68, 97); ax.set_ylim(7, 33); ax.set_xticks([]); ax.set_yticks([]); ax.grid(False)
for s_ in ax.spines.values(): s_.set_visible(False)
for c_, l_ in [(GOOD, "churn <= 3.5%"), (WARN, "3.5% to 4.5%"), (BAD, "above 4.5%")]: ax.scatter([], [], color=c_, s=30, label=l_)
ax.legend(loc="lower left", fontsize=7, frameon=True)
ax.text(0.98, 0.02, "Placeholder: Power BI renders the Bing/Azure base map", transform=ax.transAxes, ha="right", fontsize=6.4, color=INK2)
ac = pd.DataFrame(M["achievement_by_channel"]).T
o_ = ac.sort_values("ach")
ax = panel(fig, bg, 0.325, 0.40, 0.32, 0.37, "Target Achievement % by channel", pad=(0.085, 0.03, 0.01, 0.06))
pv = o_["ach"].astype(float)
ax.barh([SHORT[i] for i in o_.index], pv, color=[ach_col(p_) for p_ in pv], height=0.6)
for i, p_ in enumerate(pv): ax.text(p_ + 0.004, i, f"{p_:.0%}", va="center", fontsize=7.2)
ax.axvline(0.9, color=INK2, ls=":", lw=0.8); ax.axvline(1.0, color=INK2, ls=":", lw=0.8); ax.set_xlim(0.85, pv.max() * 1.07); ax.xaxis.set_major_formatter(pct_axis()); ax.grid(axis="y", visible=False)
o_ = ac.sort_values("util")
ax = panel(fig, bg, 0.655, 0.40, 0.33, 0.37, "Budget Utilisation % by channel", pad=(0.085, 0.03, 0.01, 0.06))
pv = o_["util"].astype(float)
ax.barh([SHORT[i] for i in o_.index], pv, color=[bud_col(p_) for p_ in pv], height=0.6)
for i, p_ in enumerate(pv): ax.text(p_ + 0.003, i, f"{p_:.0%}", va="center", fontsize=7.2)
ax.axvline(0.95, color=INK2, ls=":", lw=0.8); ax.axvline(1.05, color=INK2, ls=":", lw=0.8); ax.set_xlim(0.88, pv.max() * 1.05); ax.xaxis.set_major_formatter(pct_axis()); ax.grid(axis="y", visible=False)
ax = panel(fig, bg, 0.325, 0.02, 0.32, 0.365, "6-month survival: coupon vs no coupon (Google + Meta)", pad=(0.05, 0.06, 0.012, 0.06))
vals = [cpk["same_channels"]["6-Month Survival %"], cpk["coupon"]["6-Month Survival %"]]
ax.bar([0, 1], vals, 0.55, color=[S[0], S[3]])
for i, v in enumerate(vals): ax.text(i, v + 0.02, f"{v:.0%}", ha="center", fontsize=8)
ax.set_xticks([0, 1], ["No coupon", "DIWALI70"]); ax.set_yticks([]); ax.grid(False); ax.spines["left"].set_visible(False); ax.set_ylim(0, 1)
bg.add_patch(FancyBboxPatch((0.655, 0.02), 0.33, 0.365, boxstyle="round,pad=0,rounding_size=0.006", fc="white", ec="#E1E4E8"))
bg.text(0.663, 0.362, "Region table", fontsize=9.5, fontweight="bold", color=INK, va="center")
rg = pd.DataFrame(M["by_region"]).T.sort_values("Customers", ascending=False)
rows = [[nm, f"{int(r_['Customers']):,}", f"₹{r_['ARPU']:,.0f}", f"{r_['Monthly Churn %']:.2%}", f"₹{r_['LTV']:,.0f}"] for nm, r_ in rg.iterrows()]
table(bg, 0.663, 0.32, ["Region", "Customers", "ARPU", "Churn", "LTV"], [0.665, 0.73, 0.81, 0.87, 0.925], rows, dy=0.045)
fig.savefig(SCR / "page5_targets_cities_coupons.png", facecolor=fig.get_facecolor()); plt.close(fig)

# =============================================================== Fig 8.1 Wireframe
fig = plt.figure(figsize=(8.4, 4.9), facecolor="white"); ax = fig.add_axes([0, 0, 1, 1]); ax.axis("off"); ax.set_xlim(0, 1); ax.set_ylim(0, 1)
ax.add_patch(FancyBboxPatch((0.02, 0.05), 0.96, 0.84, boxstyle="round,pad=0,rounding_size=0.01", fc="#F4F6F9", ec="#C9CED6"))
ax.add_patch(plt.Rectangle((0.02, 0.81), 0.96, 0.08, color=NAVY))
ax.text(0.035, 0.85, "Report Title (dynamic measure)", color="white", fontsize=9.5, fontweight="bold", va="center")
for i, s in enumerate(["Year", "Channel", "Plan", "Region"]):
    ax.add_patch(FancyBboxPatch((0.47 + i * 0.125, 0.83), 0.115, 0.04, boxstyle="round,pad=0,rounding_size=0.005", fc="white", ec="white"))
    ax.text(0.5275 + i * 0.125, 0.85, s + " slicer", ha="center", va="center", fontsize=6.8)
for i in range(6):
    ax.add_patch(FancyBboxPatch((0.035 + i * 0.157, 0.67), 0.145, 0.12, boxstyle="round,pad=0,rounding_size=0.005", fc="white", ec="#C9CED6"))
    ax.text(0.035 + i * 0.157 + 0.0725, 0.745, f"KPI card {i+1}", ha="center", fontsize=7.5, fontweight="bold", color=INK)
    ax.text(0.035 + i * 0.157 + 0.0725, 0.70, "value + vs LY label", ha="center", fontsize=6.6, color=INK2)
for (x, y, w, h, t1, t2) in [(0.035, 0.37, 0.47, 0.285, "Main chart: trend over time", "column / line, actual vs target"),
                             (0.515, 0.37, 0.45, 0.285, "Efficiency trend", "line, CAC / churn / survival"), (0.035, 0.07, 0.36, 0.285, "Comparison", "bar chart by category"),
                             (0.405, 0.07, 0.56, 0.285, "Detail", "table / matrix, drill-through source")]:
    ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0,rounding_size=0.005", fc="white", ec="#C9CED6"))
    ax.text(x + w / 2, y + h / 2 + 0.02, t1, ha="center", fontsize=8.5, fontweight="bold", color=INK)
    ax.text(x + w / 2, y + h / 2 - 0.035, t2, ha="center", fontsize=7.2, color=INK2)
ax.text(0.5, 0.95, "Every page shares one layout: header and slicers, KPI row, then four visuals", ha="center", fontsize=11, fontweight="bold", color=INK)
ax.text(0.02, 0.015, "Canvas 16:9 (1280 x 720 px). Header and slicers are synced on all five pages. Reading order: top-left to bottom-right.", fontsize=7.2, color=INK2)
fig.savefig(FIG / "fig8_1_wireframe.png"); plt.close(fig)

# =============================================================== design markdown
md = ["# Dashboard page design - Customer Acquisition Cost and ROI Analysis", "",
      "Canvas: 16:9 (1280 x 720). Theme: `06_CAC_ROI_Theme.json` (View > Themes > Browse for themes).",
      "Every page: navy header with the **Report Title** measure, synced slicers on the right, a KPI row, then four visuals. Reference renders are in `/screens`.",
      "Note: Marketing Spend, CAC, LTV:CAC, payback and ROI follow the Channel and Date slicers only - spend is not recorded by plan, segment or city.", ""]
for p in PAGES:
    md += [f"## Page {p['no']} - {p['name']}  ({p['bqs']})", "", p["purpose"], "", f"**Slicers:** {', '.join(p['slicers'])}", "",
           "| # | Visual | Fields | Formatting / notes |", "|---|---|---|---|"]
    md += [f"| {i} | {v} | {f} | {fm} |" for i, (v, f, fm) in enumerate(p["visuals"], 1)] + [""]
md += ["## Drill-through and tooltip pages", ""] + [f"- **{a}:** {b}" for a, b in DRILL_TOOLTIP] + [""]
md += ["## Interactivity checklist", "", "1. View > Sync slicers: sync Year, Channel, Plan and Region across all five pages.",
       "2. Format > Edit interactions: KPI cards filter only; the 'by year' charts ignore the Year slicer.",
       "3. Coupon Code slicer on Page 5: compare DIWALI70 with No coupon.",
       "4. Drill-through: right-click a customer (Page 4 table) > Drill through > Customer Details.",
       "5. Report-page tooltip: Channel Tooltip on every channel chart.",
       "6. Conditional formatting: LTV:CAC Colour and Payback Colour (Format > Field value); red bars for negative Realised ROI %."]
(ROOT / "powerbi" / "07_Dashboard_Page_Design.md").write_text("\n".join(md) + "\n", encoding="utf-8")
print("diagrams + mock-ups + design md written")
