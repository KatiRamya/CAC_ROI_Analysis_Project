"""05_eda_charts.py - the 10 exploratory-analysis charts used in Chapter 7 (saved to eda/)."""
from pathlib import Path
import importlib.util, sys, json
import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from chart_style import *  # noqa: F401,F403
import matplotlib.pyplot as plt

spec = importlib.util.spec_from_file_location("cm", ROOT / "scripts" / "03_compute_metrics.py")
cm = importlib.util.module_from_spec(spec); spec.loader.exec_module(cm)
OUT = ROOT / "eda"; OUT.mkdir(exist_ok=True)
d = cm.load(); m, sp = d["m"], d["sp"]; K = cm.kpis
M = json.load(open(ROOT / "data/_generated/metrics.json"))
O = M["overall"]
W = 7.6
MON = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
SHORT = {"Google Search": "Google", "Meta Ads": "Meta", "YouTube Ads": "YouTube", "Field Sales": "Field Sales", "CA Partner Referrals": "CA Partners",
         "Customer Referrals": "Cust. Referrals", "Events & Trade Shows": "Events", "Organic / SEO": "Organic"}
YRS = ["2023", "2024", "2025"]


def save(fig, name):
    fig.savefig(OUT / name); plt.close(fig)


def clean(ax):
    ax.grid(False); ax.set_yticks([]); ax.spines["left"].set_visible(False)


def title(fig, t):
    fig.suptitle(t, x=0.02, ha="left", fontsize=11.5, fontweight="bold", y=1.04)


rs = lambda v: f"₹{v:,.0f}"  # noqa: E731

# 7.1 customers and spend by year; paid digital CAC with / without coupon sign-ups
by = M["by_year"]; pc = M["paid_cac"]
fig, axes = plt.subplots(1, 3, figsize=(W, 3.0))
x = np.arange(3)
cust = [by[y]["Customers"] for y in YRS]; cpn = [int(((m.Year == int(y)) & (m["Coupon Code"] == "DIWALI70")).sum()) for y in YRS]
axes[0].bar(x, np.array(cust) - np.array(cpn), 0.55, color=S[0], label="No coupon")
axes[0].bar(x, cpn, 0.55, bottom=np.array(cust) - np.array(cpn), color=S[3], label="DIWALI70 coupon", edgecolor="white", linewidth=1.2)
for i in range(3): axes[0].text(i, cust[i] * 1.02, f"{cust[i]:,}", ha="center", fontsize=7.5)
axes[0].set_xticks(x, YRS); clean(axes[0]); axes[0].set_ylim(0, max(cust) * 1.22); axes[0].legend(fontsize=6.8, loc="upper left")
axes[0].set_title("New paying customers", fontsize=10)
spd = [by[y]["Marketing Spend"] for y in YRS]
axes[1].bar(x, spd, 0.55, color=S[1])
for i in range(3): axes[1].text(i, spd[i] * 1.02, inr(spd[i], 2), ha="center", fontsize=7.2)
axes[1].set_xticks(x, YRS); clean(axes[1]); axes[1].set_ylim(0, max(spd) * 1.2); axes[1].set_title("Marketing spend", fontsize=10)
wc = [pc[y]["with_coupon"] for y in YRS]; nc = [pc[y]["without_coupon"] for y in YRS]
axes[2].bar(x - 0.19, nc, 0.36, color=S[0], label="Excl. coupon"); axes[2].bar(x + 0.19, wc, 0.36, color=MUTED, label="All sign-ups")
for i in range(3):
    axes[2].text(i - 0.19, nc[i] * 1.02, f"{nc[i]/1000:.1f}K", ha="center", fontsize=6.8); axes[2].text(i + 0.19, wc[i] * 1.02, f"{wc[i]/1000:.1f}K", ha="center", fontsize=6.8, color=INK2)
axes[2].set_xticks(x, YRS); clean(axes[2]); axes[2].set_ylim(0, max(nc + wc) * 1.25); axes[2].legend(fontsize=6.8, loc="upper left")
axes[2].set_title("Paid digital CAC (₹)", fontsize=10)
title(fig, "Customers and spend grow every year; paid CAC rises once coupon sign-ups are excluded"); fig.tight_layout(); save(fig, "fig7_1_growth.png")

# 7.2 seasonality (coupon sign-ups excluded)
ymn = M["year_month_no_coupon"]
fig, axes = plt.subplots(1, 2, figsize=(W, 3.1), gridspec_kw={"width_ratios": [1.6, 1]})
for i, y in enumerate(YRS):
    axes[0].plot(range(1, 13), [ymn[f"{y}-{mo:02d}"] for mo in range(1, 13)], marker="o", ms=3, lw=1.7, color=S[i], label=y)
axes[0].set_xticks(range(1, 13), [s_[0] for s_ in MON], fontsize=7.5); axes[0].legend(fontsize=7.5, loc="upper right", ncol=3)
axes[0].axvspan(2.6, 4.4, color="#EEF5FD", zorder=0); axes[0].axvspan(9.6, 11.4, color="#F2F2F2", zorder=0); axes[0].set_ylim(0, None)
axes[0].set_title("New customers by month (excluding coupon sign-ups)", fontsize=10)
bm = M["by_month_no_coupon"]; avg = np.mean(list(bm.values()))
idx = [bm[str(mo)] / avg * 100 for mo in range(1, 13)]
axes[1].bar(range(1, 13), idx, color=[S[0] if v >= 115 else (BAD if v <= 80 else MUTED) for v in idx], width=0.65)
for i, v in enumerate(idx):
    if v >= 115 or v <= 80: axes[1].text(i + 1, v + 2, f"{v:.0f}", ha="center", fontsize=7)
axes[1].axhline(100, color=INK2, lw=0.8, ls="--"); axes[1].set_xticks(range(1, 13), [s_[0] for s_ in MON], fontsize=7.5)
axes[1].set_title("Seasonal index (average month = 100)", fontsize=10); axes[1].set_ylim(0, max(idx) * 1.15)
title(fig, "Sign-ups peak at the financial-year turn (Mar-Apr) and dip during the festive season"); fig.tight_layout(); save(fig, "fig7_2_seasonality.png")

# 7.3 LTV:CAC and realised ROI by channel
cd = pd.DataFrame(M["by_channel"]).T.sort_values("LTV:CAC")
fig, axes = plt.subplots(1, 2, figsize=(W, 3.3))
v = cd["LTV:CAC"].astype(float); lab = [SHORT[i] for i in cd.index]
axes[0].barh(lab, v, 0.6, color=[BAD if a < 1 else (WARN if a < 3 else S[0]) for a in v])
for i, a in enumerate(v): axes[0].text(a + 0.3, i, f"{a:.1f}x", va="center", fontsize=7.6)
axes[0].axvline(1, color=BAD, ls="--", lw=0.9); axes[0].axvline(3, color=INK2, ls=":", lw=0.9)
axes[0].text(1.1, -0.9, "1x", fontsize=7, color=BAD); axes[0].text(3.1, -0.9, "3x benchmark", fontsize=7, color=INK2)
axes[0].set_xlim(0, v.max() * 1.18); axes[0].set_xticks([]); axes[0].grid(False); axes[0].set_title("LTV:CAC", fontsize=10); axes[0].set_ylim(-1.2, len(v) - 0.4)
r = cd["Realised ROI %"].astype(float)
axes[1].barh(lab, r, 0.6, color=[BAD if a < 0 else S[2] for a in r])
for i, a in enumerate(r): axes[1].text(a + (0.08 if a >= 0 else -0.08), i, f"{a:+.0%}", va="center", ha="left" if a >= 0 else "right", fontsize=7.6)
axes[1].axvline(0, color=INK2, lw=0.8); axes[1].set_xlim(r.min() * 1.9, r.max() * 1.25); axes[1].set_xticks([]); axes[1].grid(False); axes[1].set_yticks([])
axes[1].set_title("Realised ROI to date", fontsize=10); axes[1].set_ylim(-1.2, len(v) - 0.4)
title(fig, "Events & Trade Shows is the only channel whose customers are worth less than they cost"); fig.tight_layout(); save(fig, "fig7_3_channel_ltv_cac.png")

# 7.4 cheap-CAC trap: CAC vs churn, CAC and LTV side by side
fig, axes = plt.subplots(1, 2, figsize=(W, 3.3), gridspec_kw={"width_ratios": [1.15, 1]})
cdd = pd.DataFrame(M["by_channel"]).T
for i, (c, r_) in enumerate(cdd.iterrows()):
    col = BAD if c in ("Meta Ads", "Events & Trade Shows") else (S[2] if c in ("CA Partner Referrals", "Customer Referrals", "Field Sales") else S[0])
    axes[0].scatter(r_["CAC"], r_["Monthly Churn %"], s=r_["Customers"] / 6, color=col, alpha=0.8, edgecolor="white", linewidth=1)
    off = {"Meta Ads": (300, 0.004), "Events & Trade Shows": (-5200, 0.006), "Organic / SEO": (-2900, 0.004), "Google Search": (400, 0.003),
           "YouTube Ads": (400, 0.003), "Field Sales": (400, -0.004), "CA Partner Referrals": (-2600, -0.006), "Customer Referrals": (-1450, -0.0065)}[c]
    axes[0].text(r_["CAC"] + off[0], r_["Monthly Churn %"] + off[1], SHORT[c], fontsize=7)
axes[0].xaxis.set_major_formatter(FuncFormatter(lambda v_, _: f"₹{v_/1000:.0f}K")); axes[0].yaxis.set_major_formatter(pct_axis(1))
axes[0].set_xlabel("CAC", fontsize=8); axes[0].set_ylabel("Monthly churn", fontsize=8); axes[0].set_title("CAC vs monthly churn (size = customers)", fontsize=10)
axes[0].set_xlim(0, cdd["CAC"].max() * 1.15); axes[0].set_ylim(0, cdd["Monthly Churn %"].max() * 1.25)
sel = ["Meta Ads", "Google Search", "YouTube Ads", "CA Partner Referrals"]
xx = np.arange(len(sel))
axes[1].bar(xx - 0.19, [cdd.loc[c, "CAC"] for c in sel], 0.36, color=S[1], label="CAC")
axes[1].bar(xx + 0.19, [cdd.loc[c, "LTV"] for c in sel], 0.36, color=S[0], label="LTV")
for i, c in enumerate(sel):
    axes[1].text(i - 0.19, cdd.loc[c, "CAC"] + 900, f"{cdd.loc[c, 'CAC']/1000:.1f}K", ha="center", fontsize=6.6)
    axes[1].text(i + 0.19, cdd.loc[c, "LTV"] + 900, f"{cdd.loc[c, 'LTV']/1000:.1f}K", ha="center", fontsize=6.6)
axes[1].set_xticks(xx, [SHORT[c] for c in sel], fontsize=7.5); clean(axes[1]); axes[1].set_ylim(0, cdd.loc[sel, "LTV"].max() * 1.15)
axes[1].legend(fontsize=7, loc="upper left"); axes[1].set_title("CAC and LTV (₹)", fontsize=10)
title(fig, "Meta brings the cheapest paid customers, but they churn fastest"); fig.tight_layout(); save(fig, "fig7_4_cac_vs_churn.png")

# 7.5 activation vs 6-month survival
ac = M["activation"]; pts = pd.DataFrame(ac["points"])
fig, axes = plt.subplots(1, 2, figsize=(W, 3.1))
axes[0].scatter(pts["days"], pts["survival"], s=np.clip(pts["customers"] / 8, 12, 90), color=S[0], alpha=0.85, edgecolor="white", linewidth=0.8)
xx = np.linspace(pts["days"].min(), pts["days"].max(), 50); axes[0].plot(xx, ac["intercept"] + ac["slope"] * xx, color=S[1], ls="--", lw=1.4)
axes[0].text(0.97, 0.92, f"r = {ac['r']:.2f}  (n = {ac['n']} day values)", transform=axes[0].transAxes, ha="right", fontsize=7.8, color=INK2)
axes[0].yaxis.set_major_formatter(pct_axis()); axes[0].set_xlabel("Days to first invoice", fontsize=8); axes[0].set_title("6-month survival by days to first invoice", fontsize=10)
axes[0].set_ylim(0, 1.02)
bs = ac["band_survival"]; bands = sorted(bs)
axes[1].bar(range(len(bands)), [bs[b] for b in bands], 0.6, color=[S[0] if bs[b] >= 0.75 else (WARN if bs[b] >= 0.55 else BAD) for b in bands])
for i, b in enumerate(bands): axes[1].text(i, bs[b] + 0.02, f"{bs[b]:.0%}", ha="center", fontsize=7.6)
axes[1].set_xticks(range(len(bands)), [b.split(". ")[1].replace(" days", "") for b in bands], fontsize=7.5); clean(axes[1]); axes[1].set_ylim(0, 1.08)
axes[1].set_xlabel("Days to first invoice", fontsize=8); axes[1].set_title("6-month survival by activation band", fontsize=10)
title(fig, "Customers who start invoicing quickly are far more likely to stay"); fig.tight_layout(); save(fig, "fig7_5_activation.png")

# 7.6 onboarding step change by quarter
oq = M["onboarding_quarter"]; qs = sorted(oq)
fig, axes = plt.subplots(1, 2, figsize=(W, 3.1))
xq = np.arange(len(qs)); cut = qs.index("2024Q3")
axes[0].plot(xq, [oq[q]["median_days"] for q in qs], color=S[0], marker="o", ms=3.5, lw=1.8)
axes[0].axvline(cut - 0.5, color=INK2, ls="--", lw=0.9); axes[0].text(cut - 0.35, 1.0, "WhatsApp\nonboarding", fontsize=7, color=INK2)
axes[0].set_xticks(xq, [q.replace("Q", "\nQ") for q in qs], fontsize=6.4); axes[0].set_ylim(0, max(oq[q]["median_days"] for q in qs) * 1.3)
axes[0].set_title("Median days to first invoice", fontsize=10)
c3 = [oq[q]["churn3"] for q in qs if q <= "2025Q3"]; qq = [q for q in qs if q <= "2025Q3"]
axes[1].plot(np.arange(len(qq)), c3, color=S[1], marker="o", ms=3.5, lw=1.8)
axes[1].axvline(cut - 0.5, color=INK2, ls="--", lw=0.9)
axes[1].set_xticks(np.arange(len(qq)), [q.replace("Q", "\nQ") for q in qq], fontsize=6.4); axes[1].yaxis.set_major_formatter(pct_axis()); axes[1].set_ylim(0, max(c3) * 1.3)
axes[1].set_title("Churned within 3 months of sign-up", fontsize=10)
title(fig, "After the July 2024 onboarding launch, activation doubled in speed and early churn halved"); fig.tight_layout(); save(fig, "fig7_6_onboarding.png")

# 7.7 Pareto of revenue and revenue by plan
pa = M["pareto"]; cum = np.array(pa["cum"]); xs = np.linspace(0, 1, len(cum))
fig, axes = plt.subplots(1, 2, figsize=(W, 3.1))
axes[0].plot(xs, cum, color=S[0], lw=2); axes[0].axhline(0.8, color=MUTED, ls="--", lw=0.8); axes[0].axvline(0.2, color=MUTED, ls="--", lw=0.8)
axes[0].scatter([0.2], [pa["top20_share"]], color=S[1], zorder=3, s=25)
axes[0].annotate(f"top 20% of customers =\n{pa['top20_share']:.0%} of revenue", (0.2, pa["top20_share"]), (0.36, 0.38), fontsize=7.6, arrowprops=dict(arrowstyle="-", color=INK2, lw=0.7))
axes[0].xaxis.set_major_formatter(pct_axis()); axes[0].yaxis.set_major_formatter(pct_axis()); axes[0].set_xlabel("Share of customers (ranked by revenue)", fontsize=8)
axes[0].set_title("Cumulative share of revenue to date", fontsize=10); axes[0].set_ylim(0, 1.02); axes[0].set_xlim(0, 1)
bp = M["by_plan"]; pl_ = ["Starter", "Growth", "Pro"]
csh = [bp[p_]["Customers"] / O["Customers"] for p_ in pl_]; rsh = [bp[p_]["Revenue to Date"] / O["Revenue to Date"] for p_ in pl_]
xx = np.arange(3)
axes[1].bar(xx - 0.19, csh, 0.36, color=MUTED, label="Share of customers"); axes[1].bar(xx + 0.19, rsh, 0.36, color=S[0], label="Share of revenue")
for i in range(3):
    axes[1].text(i - 0.19, csh[i] + 0.012, f"{csh[i]:.0%}", ha="center", fontsize=7); axes[1].text(i + 0.19, rsh[i] + 0.012, f"{rsh[i]:.0%}", ha="center", fontsize=7)
axes[1].set_xticks(xx, pl_); clean(axes[1]); axes[1].set_ylim(0, max(csh + rsh) * 1.2); axes[1].legend(fontsize=7, loc="upper right")
axes[1].set_title("Customers and revenue by plan", fontsize=10)
title(fig, "A fifth of customers, mostly on bigger plans, bring most of the revenue"); fig.tight_layout(); save(fig, "fig7_7_pareto.png")

# 7.8 coupon cohort: survival curve and Meta CAC in Oct-Nov
cp = m[m["Coupon Code"] == "DIWALI70"]
ref = m[(m["Coupon Code"] == "No coupon") & m.Channel.isin(["Google Search", "Meta Ads"]) & (m["Signup Date"] <= "2024-12-31")]
ks = np.arange(1, 13)
surv = lambda q: [float((q["Months Active"] >= k).mean()) for k in ks]  # noqa: E731
sc, sr = surv(cp), surv(ref)
json.dump({"coupon": sc, "reference": sr}, open(ROOT / "data/_generated/coupon_survival.json", "w"))
fig, axes = plt.subplots(1, 2, figsize=(W, 3.1), gridspec_kw={"width_ratios": [1.5, 1]})
axes[0].plot(ks, sr, color=S[0], marker="o", ms=3, lw=1.8, label="Google + Meta, no coupon")
axes[0].plot(ks, sc, color=S[3], marker="o", ms=3, lw=1.8, label="DIWALI70 coupon")
axes[0].axvspan(0.5, 3.5, color="#FFF6DD", zorder=0); axes[0].text(1.0, 0.08, "70% discount\nmonths 1-3", fontsize=7, color=INK2)
axes[0].yaxis.set_major_formatter(pct_axis()); axes[0].set_xticks(ks); axes[0].set_xlabel("Months since sign-up", fontsize=8); axes[0].set_ylim(0, 1.05)
axes[0].legend(fontsize=7.2, loc="lower left", bbox_to_anchor=(0.25, 0.0)); axes[0].set_title("Share of customers still paying", fontsize=10)
cc = M["coupon"]; labs = ["Oct-Nov\n2023", "Oct-Nov\n2024", "Oct-Nov\n2025"]
vals = [cc["meta_oct_nov_2023"]["cac"], cc["meta_oct_nov_2024"]["cac"], cc["meta_oct_nov_2025"]["cac"]]
axes[1].bar(range(3), vals, 0.55, color=[MUTED, S[3], MUTED])
for i, v_ in enumerate(vals): axes[1].text(i, v_ * 1.03, rs(v_), ha="center", fontsize=7.6)
axes[1].set_xticks(range(3), labs, fontsize=7.5); clean(axes[1]); axes[1].set_ylim(0, max(vals) * 1.2); axes[1].set_title("Meta Ads CAC in Oct-Nov", fontsize=10)
title(fig, "The DIWALI70 coupon made Meta look cheap, but most coupon customers left when the discount ended"); fig.tight_layout(); save(fig, "fig7_8_coupon.png")

# 7.9 target achievement and budget utilisation by channel
ac_ = pd.DataFrame(M["achievement_by_channel"]).T.sort_values("ach")
fig, axes = plt.subplots(1, 2, figsize=(W, 3.2))
v = ac_["ach"].astype(float); lab = [SHORT[i] for i in ac_.index]
axes[0].barh(lab, v, 0.6, color=[GOOD if a >= 1 else (WARN if a >= 0.9 else BAD) for a in v])
for i, a in enumerate(v): axes[0].text(a + 0.005, i, f"{a:.0%}", va="center", fontsize=7.6)
axes[0].axvline(1, color=INK2, ls="--", lw=0.9); axes[0].set_xlim(0.8, v.max() * 1.08); axes[0].xaxis.set_major_formatter(pct_axis())
axes[0].set_title("New customers vs target, 2023-2025", fontsize=10); axes[0].tick_params(axis="x", labelsize=7.5)
u = ac_["util"].astype(float)
axes[1].barh(lab, u, 0.6, color=[GOOD if abs(a - 1) <= 0.05 else (WARN if abs(a - 1) <= 0.10 else BAD) for a in u])
for i, a in enumerate(u): axes[1].text(a + 0.004, i, f"{a:.0%}", va="center", fontsize=7.6)
axes[1].axvline(1, color=INK2, ls="--", lw=0.9); axes[1].set_xlim(0.85, u.max() * 1.06); axes[1].xaxis.set_major_formatter(pct_axis()); axes[1].set_yticks([])
axes[1].set_title("Spend vs budget, 2023-2025", fontsize=10); axes[1].tick_params(axis="x", labelsize=7.5)
title(fig, "Paid digital and organic beat their customer targets; field sales and referrals fell short"); fig.tight_layout(); save(fig, "fig7_9_targets.png")

# 7.10 realised ROI by sign-up year and CAC payback by channel
cr = M["cohort_roi"]
fig, axes = plt.subplots(1, 2, figsize=(W, 3.1), gridspec_kw={"width_ratios": [1, 1.3]})
spd = [cr[y]["spend"] for y in YRS]; gpd = [cr[y]["gp"] for y in YRS]
x = np.arange(3)
axes[0].bar(x - 0.19, spd, 0.36, color=S[1], label="Spend"); axes[0].bar(x + 0.19, gpd, 0.36, color=S[0], label="Gross profit to date")
for i in range(3):
    roi = gpd[i] / spd[i] - 1
    axes[0].text(i, max(spd[i], gpd[i]) * 1.04, f"ROI {roi:+.0%}", ha="center", fontsize=7.4, color=BAD if roi < 0 else INK)
axes[0].set_xticks(x, [f"{y}\nsign-ups" for y in YRS], fontsize=7.5); clean(axes[0]); axes[0].set_ylim(0, max(spd + gpd) * 1.2); axes[0].legend(fontsize=6.8, loc="upper center", bbox_to_anchor=(0.5, -0.2), ncol=2)
axes[0].set_title("Spend vs gross profit by sign-up year", fontsize=10)
pb = cd.sort_values("CAC Payback (months)", ascending=False)
pv = pb["CAC Payback (months)"].astype(float)
axes[1].barh([SHORT[i] for i in pb.index], pv, 0.6, color=[GOOD if a <= 12 else (WARN if a <= 24 else BAD) for a in pv])
for i, a in enumerate(pv): axes[1].text(a + 0.3, i, f"{a:.1f}", va="center", fontsize=7.6)
axes[1].axvline(12, color=INK2, ls=":", lw=0.9); axes[1].set_xlim(0, pv.max() * 1.15); axes[1].set_xticks([]); axes[1].grid(False)
axes[1].set_title("CAC payback (months of gross profit)", fontsize=10)
title(fig, "Recent cohorts have not paid back yet; Events takes almost two years to recover its CAC"); fig.tight_layout(); save(fig, "fig7_10_payback.png")
print("EDA charts saved:", len(list(OUT.glob("*.png"))))
