"""
03_compute_metrics.py - computes every figure used in the report, unit tests and charts, independently
of Excel and Power BI, from the Excel workbook. Output: data/_generated/metrics.json
"""
from pathlib import Path
import json
import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
XLSX = ROOT / "data" / "CAC_ROI_Data.xlsx"
OUT = ROOT / "data" / "_generated" / "metrics.json"
ONBOARD = pd.Timestamp("2024-07-01")
ELIGIBLE_TO = pd.Timestamp("2025-06-30")     # sign-ups that could have stayed 6 months by Dec 2025
PAID = ["Google Search", "Meta Ads", "YouTube Ads"]


def band(s, edges, labels):
    return np.select([s <= e for e in edges], labels[:-1], labels[-1])


def load():
    x = pd.read_excel(XLSX, sheet_name=None)
    f, ch, pl, sg, g, sp, tg, k = (x[n] for n in ["Customers", "Channels", "Plans", "Segments", "Geography", "ChannelSpend", "Targets", "KPI_Thresholds"])
    f["Signup Date"] = pd.to_datetime(f["Signup Date"]); f["Churn Date"] = pd.to_datetime(f["Churn Date"])
    sp["Month Start"] = pd.to_datetime(sp["Month Start"]); tg["Month Start"] = pd.to_datetime(tg["Month Start"])
    # derived columns - same rules as Power Query
    m = f.merge(ch, on="Channel ID").merge(pl, on="Plan ID").merge(sg, on="Segment ID").merge(g, on="Geo ID")
    m["Gross Profit to Date (INR)"] = m["Revenue to Date (INR)"] * m["Gross Margin %"]
    m["Is Churned"] = (m["Status"] == "Churned").astype(int)
    m["Activation Band"] = band(m["Days to First Invoice"], [1, 3, 7, 14, 30],
                                ["1. 0-1 days", "2. 2-3 days", "3. 4-7 days", "4. 8-14 days", "5. 15-30 days", "6. 31-45 days"])
    m["Tenure Band"] = band(m["Months Active"], [3, 6, 12, 24], ["1. 1-3 months", "2. 4-6 months", "3. 7-12 months", "4. 13-24 months", "5. 25-36 months"])
    m["Store Band"] = band(m["Stores"], [1, 3, 10], ["1. 1 store", "2. 2-3 stores", "3. 4-10 stores", "4. 11+ stores"])
    m["6M Survival"] = np.where(m["Signup Date"] > ELIGIBLE_TO, "Not yet eligible", np.where(m["Months Active"] >= 6, "Survived", "Churned before 6 months"))
    m["Year"] = m["Signup Date"].dt.year; m["Month No"] = m["Signup Date"].dt.month
    m["Month Start"] = m["Signup Date"].dt.to_period("M").dt.to_timestamp()
    m["Onboarding Period"] = np.where(m["Signup Date"] >= ONBOARD, "WhatsApp onboarding (Jul 2024+)", "Before onboarding programme")
    sp = sp.merge(ch[["Channel ID", "Channel", "Channel Group"]], on="Channel ID"); sp["Year"] = sp["Month Start"].dt.year
    tg = tg.merge(ch[["Channel ID", "Channel"]], on="Channel ID"); tg["Year"] = tg["Month Start"].dt.year
    return dict(f=f, ch=ch, pl=pl, sg=sg, g=g, sp=sp, tg=tg, k=k, m=m)


def kpis(df, spend=None, trials=None, leads=None):
    """Same definitions as the DAX measures. Spend only applies to channel / time slices."""
    dv = lambda a, b: float(a) / float(b) if b else None  # noqa: E731
    n = len(df); ch_ = int(df["Is Churned"].sum()); cm = int(df["Months Active"].sum())
    rev = float(df["Revenue to Date (INR)"].sum()); gp = float(df["Gross Profit to Date (INR)"].sum())
    arpu = dv(rev, cm); churn = dv(ch_, cm); gm = dv(gp, rev)
    ltv = arpu * gm / churn if (arpu and gm and churn) else None
    el = df[df["6M Survival"] != "Not yet eligible"]
    out = {"Customers": n, "Active Customers": n - ch_, "Churned Customers": ch_, "Customer-Months": cm, "Revenue to Date": rev,
           "Gross Profit to Date": gp, "Discount": float(df["Discount (INR)"].sum()), "ARPU": arpu, "Monthly Churn %": churn, "Gross Margin %": gm,
           "LTV": ltv, "Avg Days to First Invoice": float(df["Days to First Invoice"].mean()) if n else None,
           "Median Days to First Invoice": float(df["Days to First Invoice"].median()) if n else None,
           "6-Month Survival %": dv((el["6M Survival"] == "Survived").sum(), len(el)), "Revenue per Customer": dv(rev, n),
           "Churned within 3 Months %": dv(((df["Months Active"] <= 3) & (df["Is Churned"] == 1)).sum(), n)}
    if spend is not None:
        cac = dv(spend, n)
        out.update({"Marketing Spend": float(spend), "CAC": cac, "LTV:CAC": dv(ltv, cac) if (ltv and cac) else None,
                    "CAC Payback (months)": dv(cac, arpu * gm) if (cac is not None and arpu and gm) else None, "Realised ROI %": dv(gp - spend, spend)})
    if trials is not None:
        out.update({"Trials": int(trials), "Leads": int(leads), "Trial-to-Paid %": dv(n, trials), "Lead-to-Trial %": dv(trials, leads)})
    return out


def main():
    d = load(); m, sp, tg = d["m"], d["sp"], d["tg"]
    S = lambda q: (q["Spend (INR)"].sum(), q["Trials"].sum(), q["Leads"].sum())  # noqa: E731
    out = {"overall": kpis(m, *S(sp))}; o = out["overall"]
    o["Target New Customers"] = int(tg["Target New Customers"].sum()); o["Budget"] = float(tg["Budget (INR)"].sum())
    o["Target Achievement %"] = o["Customers"] / o["Target New Customers"]; o["Budget Utilisation %"] = o["Marketing Spend"] / o["Budget"]
    out["by_year"] = {str(y): kpis(m[m.Year == y], *S(sp[sp.Year == y])) for y in (2023, 2024, 2025)}
    out["by_channel"] = {c: kpis(m[m.Channel == c], *S(sp[sp.Channel == c])) for c in d["ch"]["Channel"]}
    out["by_channel_group"] = {c: kpis(m[m["Channel Group"] == c], *S(sp[sp["Channel Group"] == c])) for c in d["ch"]["Channel Group"].unique()}
    out["channel_year"] = {f"{c}|{y}": kpis(m[(m.Channel == c) & (m.Year == y)], *S(sp[(sp.Channel == c) & (sp.Year == y)]))
                           for c in d["ch"]["Channel"] for y in (2023, 2024, 2025)}
    out["year_month"] = {ms.strftime("%Y-%m"): kpis(m[m["Month Start"] == ms], *S(sp[sp["Month Start"] == ms])) for ms in sorted(sp["Month Start"].unique())}
    out["by_month"] = {str(mo): kpis(m[m["Month No"] == mo], *S(sp[sp["Month Start"].dt.month == mo])) for mo in range(1, 13)}
    nc = m[m["Coupon Code"] == "No coupon"]
    out["by_month_no_coupon"] = {str(mo): int((nc["Month No"] == mo).sum()) for mo in range(1, 13)}
    out["year_month_no_coupon"] = {ms.strftime("%Y-%m"): int((nc["Month Start"] == ms).sum()) for ms in sorted(sp["Month Start"].unique())}
    for col, key in [("Plan", "by_plan"), ("Segment", "by_segment"), ("Region", "by_region"), ("City", "by_city"), ("City Tier", "by_city_tier"),
                     ("Activation Band", "by_activation_band"), ("Tenure Band", "by_tenure_band"), ("Store Band", "by_store_band"), ("Coupon Code", "by_coupon"),
                     ("Onboarding Period", "by_onboarding"), ("6M Survival", "by_6m_survival")]:
        out[key] = {str(k_): kpis(q) for k_, q in m.groupby(col)}
    # P1 paid digital CAC with and without coupon sign-ups
    pd_m = m[m.Channel.isin(PAID)]; pd_s = sp[sp.Channel.isin(PAID)]
    out["paid_cac"] = {str(y): {"with_coupon": pd_s.loc[pd_s.Year == y, "Spend (INR)"].sum() / (pd_m.Year == y).sum(),
                                "without_coupon": pd_s.loc[pd_s.Year == y, "Spend (INR)"].sum() / ((pd_m.Year == y) & (pd_m["Coupon Code"] == "No coupon")).sum(),
                                "spend": float(pd_s.loc[pd_s.Year == y, "Spend (INR)"].sum()), "customers": int((pd_m.Year == y).sum())} for y in (2023, 2024, 2025)}
    # P4 activation vs 6-month survival (eligible sign-ups, days 0-30 with >= 30 customers)
    el = m[m["6M Survival"] != "Not yet eligible"]
    pts = []
    for dd, q in el.groupby("Days to First Invoice"):
        if dd <= 30 and len(q) >= 30: pts.append({"days": int(dd), "customers": len(q), "survival": float((q["6M Survival"] == "Survived").mean())})
    x = np.array([p_["days"] for p_ in pts], float); y = np.array([p_["survival"] for p_ in pts])
    slope, intercept = np.polyfit(x, y, 1)
    out["activation"] = {"r": float(np.corrcoef(x, y)[0, 1]), "n": len(pts), "slope": float(slope), "intercept": float(intercept), "points": pts,
                         "eligible": int(len(el)), "min_days": int(x.min()), "max_days": int(x.max()),
                         "band_survival": {b: float((q["6M Survival"] == "Survived").mean()) for b, q in el.groupby("Activation Band")}}
    # P7 onboarding: matched 12-month windows, coupon sign-ups excluded
    win = lambda df, a, b: df[(df["Signup Date"] >= a) & (df["Signup Date"] < b) & (df["Coupon Code"] == "No coupon")]  # noqa: E731
    out["onboarding"] = {"before": kpis(win(m, "2023-07-01", "2024-07-01")), "after": kpis(win(m, "2024-07-01", "2025-07-01"))}
    out["onboarding_quarter"] = {}
    for qs, q in nc.groupby(nc["Signup Date"].dt.to_period("Q")):
        out["onboarding_quarter"][str(qs)] = {"median_days": float(q["Days to First Invoice"].median()),
                                             "churn3": float(((q["Months Active"] <= 3) & (q["Is Churned"] == 1)).mean()), "customers": int(len(q))}
    # P8 coupon cohort vs the same channels (Google + Meta), same sign-up window and the same months a year earlier/later
    cp = m[m["Coupon Code"] == "DIWALI70"]
    same = m[(m["Coupon Code"] == "No coupon") & m.Channel.isin(["Google Search", "Meta Ads"]) & (m["Signup Date"] <= ELIGIBLE_TO)]
    out["coupon"] = {"coupon": kpis(cp), "same_channels": kpis(same), "customers": int(len(cp)), "share_meta": float((cp.Channel == "Meta Ads").mean()),
                     "starter_share": float((cp.Plan == "Starter").mean()), "starter_share_others": float((same.Plan == "Starter").mean()),
                     "churn_month4": float(((cp["Months Active"] == 4) & (cp["Is Churned"] == 1)).mean()),
                     "churn_month4_others": float(((same["Months Active"] == 4) & (same["Is Churned"] == 1)).mean()),
                     "discount": float(cp["Discount (INR)"].sum())}
    for lab, a, b in [("oct_nov_2023", "2023-10-01", "2023-12-01"), ("oct_nov_2024", "2024-10-01", "2024-12-01"), ("oct_nov_2025", "2025-10-01", "2025-12-01")]:
        q = m[(m.Channel == "Meta Ads") & (m["Signup Date"] >= a) & (m["Signup Date"] < b)]; s_ = sp[(sp.Channel == "Meta Ads") & (sp["Month Start"] >= a) & (sp["Month Start"] < b)]
        out["coupon"]["meta_" + lab] = {"customers": int(len(q)), "spend": float(s_["Spend (INR)"].sum()), "cac": float(s_["Spend (INR)"].sum() / len(q))}
    # P5 Pareto of customers by revenue to date
    rv = m.sort_values("Revenue to Date (INR)", ascending=False)["Revenue to Date (INR)"]
    n20 = int(round(len(rv) * 0.2))
    out["pareto"] = {"customers": len(rv), "top20_n": n20, "top20_share": float(rv.head(n20).sum() / rv.sum()),
                     "customers_for_80": int((rv.cumsum() / rv.sum() < 0.8).sum() + 1), "bottom50_share": float(rv.tail(len(rv) // 2).sum() / rv.sum()),
                     "cum": [float(v) for v in (rv.cumsum() / rv.sum()).values[::10]],
                     "top20_multistore": float((m.loc[rv.head(n20).index, "Stores"] > 1).mean()), "all_multistore": float((m["Stores"] > 1).mean()),
                     "top20_pro_growth": float(m.loc[rv.head(n20).index, "Plan"].isin(["Growth", "Pro"]).mean()), "all_pro_growth": float(m["Plan"].isin(["Growth", "Pro"]).mean())}
    # cohorts: realised ROI by sign-up year and cumulative GP by months since sign-up (channel)
    out["cohort_roi"] = {str(y): {"spend": float(sp.loc[sp.Year == y, "Spend (INR)"].sum()), "gp": float(m.loc[m.Year == y, "Gross Profit to Date (INR)"].sum())} for y in (2023, 2024, 2025)}
    # targets and budget
    out["target_by_year"] = {str(y): {"target": int(q["Target New Customers"].sum()), "budget": float(q["Budget (INR)"].sum())} for y, q in tg.groupby("Year")}
    out["target_by_channel"] = {c: {"target": int(q["Target New Customers"].sum()), "budget": float(q["Budget (INR)"].sum())} for c, q in tg.groupby("Channel")}
    out["target_by_month"] = {k_.strftime("%Y-%m"): {"target": int(q["Target New Customers"].sum()), "budget": float(q["Budget (INR)"].sum())} for k_, q in tg.groupby("Month Start")}
    for key, src, t in [("achievement_by_year", "by_year", "target_by_year"), ("achievement_by_channel", "by_channel", "target_by_channel")]:
        out[key] = {k_: {"customers": out[src][k_]["Customers"], "target": v["target"], "ach": out[src][k_]["Customers"] / v["target"],
                         "spend": out[src][k_]["Marketing Spend"], "budget": v["budget"], "util": out[src][k_]["Marketing Spend"] / v["budget"]} for k_, v in out[t].items()}
    out["months_target_met"] = int(sum(out["year_month"][k_]["Customers"] >= v["target"] for k_, v in out["target_by_month"].items()))
    out["months_budget_ok"] = int(sum(abs(out["year_month"][k_]["Marketing Spend"] / v["budget"] - 1) <= 0.05 for k_, v in out["target_by_month"].items()))
    out["starter_share_by_channel"] = {c: float((q["Plan"] == "Starter").mean()) for c, q in m.groupby("Channel")}
    out["loss_channels"] = [c for c, v in out["by_channel"].items() if v["LTV:CAC"] is not None and v["LTV:CAC"] < 1]
    out["negative_roi_channels"] = [c for c, v in out["by_channel"].items() if v["Realised ROI %"] < 0]
    f = d["f"]
    out["describe"] = {col: {"mean": float(f[col].mean()), "median": float(f[col].median()), "std": float(f[col].std()), "min": float(f[col].min()),
                             "max": float(f[col].max())} for col in ["Stores", "Days to First Invoice", "Monthly Fee (INR)", "Months Active", "Revenue to Date (INR)"]}
    out["describe_spend"] = {col: {"mean": float(sp[col].mean()), "median": float(sp[col].median()), "std": float(sp[col].std()), "min": float(sp[col].min()),
                                   "max": float(sp[col].max())} for col in ["Spend (INR)", "Leads", "Trials"]}
    out["table_rows"] = {k_: int(len(v)) for k_, v in d.items() if k_ != "m"}
    y25, y24 = m[m.Year == 2025], m[m.Year == 2024]
    out["tests"] = {"cust_2025": int(len(y25)), "cust_2024": int(len(y24)), "cust_yoy_2025": float(len(y25) / len(y24) - 1),
                    "spend_2025": float(sp.loc[sp.Year == 2025, "Spend (INR)"].sum()), "spend_2024": float(sp.loc[sp.Year == 2024, "Spend (INR)"].sum())}
    json.dump(out, open(OUT, "w"), indent=1, default=float)
    print(f"Customers {o['Customers']:,} | Spend {o['Marketing Spend']:,.0f} | CAC {o['CAC']:.0f} | ARPU {o['ARPU']:.0f} | churn {o['Monthly Churn %']:.3%} | GM {o['Gross Margin %']:.1%} | "
          f"LTV {o['LTV']:.0f} | LTV:CAC {o['LTV:CAC']:.2f} | payback {o['CAC Payback (months)']:.1f} | ROI {o['Realised ROI %']:.1%} | T2P {o['Trial-to-Paid %']:.1%} | ach {o['Target Achievement %']:.1%} util {o['Budget Utilisation %']:.1%}")
    print("year", {k_: (v["Customers"], round(v["CAC"]), round(v["LTV:CAC"], 2), round(v["Realised ROI %"], 3), round(v["Monthly Churn %"], 4)) for k_, v in out["by_year"].items()})
    print("channel", {k_: (v["Customers"], round(v["CAC"]), round(v["Monthly Churn %"], 4), round(v["LTV:CAC"], 2), round(v["CAC Payback (months)"], 1), round(v["Realised ROI %"], 2), round(v["Trial-to-Paid %"], 3)) for k_, v in out["by_channel"].items()})
    print("paid cac", {k_: (round(v["with_coupon"]), round(v["without_coupon"])) for k_, v in out["paid_cac"].items()})
    print("activation r", round(out["activation"]["r"], 3), "n", out["activation"]["n"], "slope", round(slope, 4), {b: round(v, 3) for b, v in out["activation"]["band_survival"].items()})
    ob = out["onboarding"]; print("onboarding", {k_: (v["Customers"], v["Median Days to First Invoice"], round(v["Churned within 3 Months %"], 3), round(v["6-Month Survival %"], 3), round(v["Monthly Churn %"], 4)) for k_, v in ob.items()})
    c = out["coupon"]; print("coupon", c["customers"], round(c["coupon"]["6-Month Survival %"], 3), round(c["same_channels"]["6-Month Survival %"], 3), round(c["churn_month4"], 3), round(c["churn_month4_others"], 3),
                             {k_: (v["customers"], round(v["cac"])) for k_, v in c.items() if k_.startswith("meta_")})
    print("pareto", {k_: (round(v, 3) if isinstance(v, float) else v) for k_, v in out["pareto"].items() if k_ != "cum"})
    print("achv", {k_: (round(v["ach"], 3), round(v["util"], 3)) for k_, v in out["achievement_by_channel"].items()}, out["months_target_met"], out["months_budget_ok"])
    print("months", out["by_month_no_coupon"])
    print("loss", out["loss_channels"], out["negative_roi_channels"])


if __name__ == "__main__":
    main()
