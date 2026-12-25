"""
01_generate_data.py - synthetic customer-acquisition data for
"Customer Acquisition Cost and ROI Analysis" (Teks Academy mini project)

Company (fictional): Khata Cloud, a Pune-based software-as-a-service (SaaS) company that sells GST billing, inventory and
accounting software to small Indian businesses (kirana stores, pharmacies, restaurants, apparel and electronics shops,
service businesses) on monthly subscription plans. It acquires customers through eight channels.
One fact row = one paying customer acquired between Jan 2023 and Dec 2025, with what they have paid up to 31-Dec-2025.

Run:  python scripts/01_generate_data.py   (fixed seed -> identical output every time)
Out:  data/_generated/*.csv

Star schema
  Customers (fact, 10,000 rows) -> Channels, Plans, Segments, Geography (dimensions; Date is built in DAX)
  ChannelSpend (month x channel: spend, leads, trials), Targets (month x channel: target customers and budget) and
  KPIThresholds are lookup tables used by the measures.

DELIBERATE PATTERNS (what the analysis should "discover")
  P1  Growth with rising paid CAC: new customers and marketing spend grow every year, and the customer acquisition
      cost (CAC) of the paid digital channels (Google, Meta, YouTube) rises every year as they scale - once the
      coupon sign-ups of P8 are excluded (including them, 2024 paid CAC looks cheaper than it really was).
  P2  Seasonality: sign-ups peak in March-April (financial-year end, GST and new-year book-keeping) and dip in
      October-November, when shop owners are busy with the festive season.
  P3  Loss-making channel: Events & Trade Shows has the highest CAC; its customers are worth less than they cost
      (LTV:CAC below 1) and its realised ROI to date is negative.
  P4  Strong negative correlation: the more days a customer takes to send their first invoice, the fewer survive
      six months (days to first invoice vs 6-month survival, r close to -1).
  P5  Pareto concentration: the top 20% of customers (multi-store businesses on bigger plans) bring roughly
      60% of revenue to date.
  P6  Cheap-CAC trap: Meta Ads has the lowest CAC of the paid digital channels but the highest churn, so its
      LTV:CAC is the worst of them; CA-partner referrals cost more than Meta but are worth far more.
  P7  Step change: WhatsApp-guided onboarding was launched for every new customer on 1-Jul-2024 - days to first
      invoice halve and early churn falls sharply for customers who signed up after that date.
  P8  Outlier group: the "DIWALI70" coupon (70% off the first 3 months, 15-Oct to 30-Nov-2024) brought a spike of
      cheap sign-ups, mostly from Meta and Google, that churn heavily as soon as the discount ends.
"""
from pathlib import Path
import numpy as np
import pandas as pd

SEED = 2030
rng = np.random.default_rng(SEED)
ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "data" / "_generated"
OUT.mkdir(parents=True, exist_ok=True)
N_FACT = 10_000
AS_OF = pd.Timestamp("2025-12-31")
ONBOARD = pd.Timestamp("2024-07-01")
COUP_FROM, COUP_TO = pd.Timestamp("2024-10-15"), pd.Timestamp("2024-11-30")

# ------------------------------------------------------------------ Geography
GEO = [  # City, State, Region, Tier, Lat, Lon, weight
    ("Mumbai", "Maharashtra", "West", "Tier 1", 19.0760, 72.8777, 0.11), ("Delhi", "Delhi", "North", "Tier 1", 28.7041, 77.1025, 0.10),
    ("Bengaluru", "Karnataka", "South", "Tier 1", 12.9716, 77.5946, 0.08), ("Hyderabad", "Telangana", "South", "Tier 1", 17.3850, 78.4867, 0.06),
    ("Chennai", "Tamil Nadu", "South", "Tier 1", 13.0827, 80.2707, 0.05), ("Pune", "Maharashtra", "West", "Tier 1", 18.5204, 73.8567, 0.07),
    ("Kolkata", "West Bengal", "East", "Tier 1", 22.5726, 88.3639, 0.05), ("Ahmedabad", "Gujarat", "West", "Tier 1", 23.0225, 72.5714, 0.06),
    ("Surat", "Gujarat", "West", "Tier 2", 21.1702, 72.8311, 0.05), ("Jaipur", "Rajasthan", "North", "Tier 2", 26.9124, 75.7873, 0.05),
    ("Lucknow", "Uttar Pradesh", "North", "Tier 2", 26.8467, 80.9462, 0.04), ("Indore", "Madhya Pradesh", "West", "Tier 2", 22.7196, 75.8577, 0.04),
    ("Nagpur", "Maharashtra", "West", "Tier 2", 21.1458, 79.0882, 0.03), ("Coimbatore", "Tamil Nadu", "South", "Tier 2", 11.0168, 76.9558, 0.03),
    ("Kochi", "Kerala", "South", "Tier 2", 9.9312, 76.2673, 0.03), ("Bhubaneswar", "Odisha", "East", "Tier 2", 20.2961, 85.8245, 0.02),
    ("Ludhiana", "Punjab", "North", "Tier 2", 30.9010, 75.8573, 0.03), ("Patna", "Bihar", "East", "Tier 3", 25.5941, 85.1376, 0.025),
    ("Guwahati", "Assam", "East", "Tier 3", 26.1445, 91.7362, 0.02), ("Rajkot", "Gujarat", "West", "Tier 3", 22.3039, 70.8022, 0.025),
]
geo = pd.DataFrame(GEO, columns=["City", "State", "Region", "City Tier", "Latitude", "Longitude", "w"])
geo.insert(0, "Geo ID", [f"G{i+1:02d}" for i in range(len(geo))])
GTIER = dict(zip(geo["Geo ID"], geo["City Tier"]))

# ------------------------------------------------------------------ Channels
CHANNELS = [  # id, channel, group, CAC (2023, INR), base monthly churn, trial->paid, plan mix (Starter, Growth, Pro), activation speed, mix weight
    ("CH01", "Google Search", "Paid Digital", 4300, 0.032, 0.20, (0.45, 0.40, 0.15), 1.0, 0.20),
    ("CH02", "Meta Ads", "Paid Digital", 2900, 0.068, 0.11, (0.70, 0.25, 0.05), 1.35, 0.20),
    ("CH03", "YouTube Ads", "Paid Digital", 5000, 0.042, 0.15, (0.55, 0.35, 0.10), 1.15, 0.08),
    ("CH04", "Field Sales", "Direct Sales", 6800, 0.026, 0.38, (0.30, 0.48, 0.22), 0.50, 0.12),
    ("CH05", "CA Partner Referrals", "Partner", 3600, 0.017, 0.45, (0.25, 0.50, 0.25), 0.70, 0.10),
    ("CH06", "Customer Referrals", "Referral", 1500, 0.024, 0.40, (0.45, 0.40, 0.15), 0.80, 0.10),
    ("CH07", "Events & Trade Shows", "Offline", 17500, 0.050, 0.25, (0.40, 0.42, 0.18), 0.90, 0.05),
    ("CH08", "Organic / SEO", "Organic", 0, 0.030, 0.18, (0.50, 0.37, 0.13), 1.0, 0.15),
]
ch = pd.DataFrame(CHANNELS, columns=["Channel ID", "Channel", "Channel Group", "cac", "churn", "conv", "mix", "act", "w"])
CH = {r["Channel ID"]: r for _, r in ch.iterrows()}
CAC_GROWTH = {"Paid Digital": 1.16, "Direct Sales": 1.06, "Partner": 1.05, "Referral": 1.03, "Offline": 1.06, "Organic": 1.0}
COST_MODEL = {"CH01": "Pay per click", "CH02": "Pay per impression", "CH03": "Pay per view", "CH04": "Salaries and commission",
              "CH05": "Partner commission (one-time)", "CH06": "Referral credit (one-time)", "CH07": "Stall, travel and staff",
              "CH08": "Content team and tools"}

# ------------------------------------------------------------------ Plans and segments
PLANS = [("PL1", "Starter", 399, 199, 0.74, 1), ("PL2", "Growth", 899, 449, 0.80, 3), ("PL3", "Pro", 1799, 899, 0.84, 10)]
plans = pd.DataFrame(PLANS, columns=["Plan ID", "Plan", "Monthly Price (INR)", "Extra Store Price (INR)", "Gross Margin %", "Stores Included"])
PL = {r["Plan ID"]: r for _, r in plans.iterrows()}
SEGS = [  # id, segment, churn multiplier, weight, Pro tilt
    ("S1", "Kirana & General Store", 1.05, 0.28, 0.8), ("S2", "Pharmacy", 0.70, 0.15, 1.0), ("S3", "Restaurant & Cafe", 1.45, 0.17, 0.9),
    ("S4", "Apparel & Footwear", 0.95, 0.16, 1.1), ("S5", "Electronics & Mobile", 0.85, 0.12, 1.5), ("S6", "Services (Salon, Clinic)", 1.10, 0.12, 0.8),
]
seg = pd.DataFrame(SEGS, columns=["Segment ID", "Segment", "churn", "w", "pro"])
SG = {r["Segment ID"]: r for _, r in seg.iterrows()}

# ------------------------------------------------------------------ sign-ups
months = pd.date_range("2023-01-01", "2025-12-01", freq="MS")
BASE = {2023: 190, 2024: 262, 2025: 362}
SEAS = {1: 1.00, 2: 1.05, 3: 1.40, 4: 1.28, 5: 1.00, 6: 0.97, 7: 1.05, 8: 1.00, 9: 0.97, 10: 0.68, 11: 0.68, 12: 0.95}
cand = []
for m in months:
    n = rng.poisson(BASE[m.year] * SEAS[m.month])
    days = pd.date_range(m, m + pd.offsets.MonthEnd(0), freq="D")
    for _ in range(n):
        cid = rng.choice(ch["Channel ID"], p=ch["w"] / ch["w"].sum())
        cand.append((days[rng.integers(len(days))], cid, "No coupon"))
for d in pd.date_range(COUP_FROM, COUP_TO, freq="D"):              # P8 coupon spike
    for _ in range(rng.poisson(10.5)):
        cand.append((d, "CH02" if rng.random() < 0.62 else "CH01", "DIWALI70"))
cand = pd.DataFrame(cand, columns=["date", "cid", "coupon"])
keep = np.sort(rng.choice(len(cand), size=N_FACT, replace=False))
cand = cand.iloc[keep].sort_values(["date", "cid"], kind="mergesort").reset_index(drop=True)

gw = geo["w"].to_numpy() / geo["w"].sum()
tier = geo["City Tier"].to_numpy()
rows = []
for i, (d, cid, coupon) in enumerate(zip(cand["date"], cand["cid"], cand["coupon"])):
    c = CH[cid]
    # city: field sales works Tier 2/3, events happen in metros
    w = gw.copy()
    if cid == "CH04": w = w * np.where(tier == "Tier 1", 0.35, 2.2)
    if cid == "CH07": w = w * np.where(tier == "Tier 1", 2.5, 0.3)
    gid = rng.choice(geo["Geo ID"], p=w / w.sum())
    sid = rng.choice(seg["Segment ID"], p=seg["w"] / seg["w"].sum()); s = SG[sid]
    mix = np.array(c["mix"], float); mix[2] *= s["pro"]
    if coupon == "DIWALI70": mix = np.array([0.82, 0.15, 0.03])
    pid = rng.choice(plans["Plan ID"], p=mix / mix.sum()); p = PL[pid]
    u = rng.random()
    stores = 1 if u < 0.70 else (int(rng.integers(2, 4)) if u < 0.90 else (int(rng.integers(4, 11)) if u < 0.98 else int(rng.integers(11, 26))))
    if pid == "PL1": stores = min(stores, 2)
    fee = p["Monthly Price (INR)"] + max(0, stores - p["Stores Included"]) * p["Extra Store Price (INR)"]
    # activation (P4, P7)
    med = (9.0 if d < ONBOARD else 4.0) * c["act"] * (1.6 if coupon == "DIWALI70" else 1.0)
    days = int(np.clip(round(med * rng.lognormal(0, 0.65)), 0, 45))
    act_mult = 0.55 * (1 + days / 5) ** 0.6
    # monthly churn hazard
    h = c["churn"] * s["churn"] * act_mult * {"PL1": 1.15, "PL2": 1.0, "PL3": 0.80}[pid] * (0.85 if stores >= 4 else 1.0)
    early = 1.9 if d < ONBOARD else 1.15
    obs = (AS_OF.year - d.year) * 12 + (AS_OF.month - d.month) + 1          # billed months possible up to Dec 2025
    months_active, churned = obs, False
    for k in range(1, obs + 1):
        hk = h * (early if k <= 3 else 1.0)
        if coupon == "DIWALI70": hk = 0.45 if k == 4 else hk * 1.8
        if k < obs and rng.random() < min(hk, 0.95):
            months_active, churned = k, True; break
    disc_months = min(3, months_active) if coupon == "DIWALI70" else 0
    discount = round(fee * 0.70 * disc_months, 2)
    revenue = round(fee * months_active - discount, 2)
    churn_date = (d + pd.DateOffset(months=months_active)).normalize() if churned else pd.NaT
    rows.append([d, cid, pid, sid, gid, coupon, stores, days, fee, months_active, "Churned" if churned else "Active", churn_date, discount, revenue])

fact = pd.DataFrame(rows, columns=["Signup Date", "Channel ID", "Plan ID", "Segment ID", "Geo ID", "Coupon Code", "Stores", "Days to First Invoice",
                                   "Monthly Fee (INR)", "Months Active", "Status", "Churn Date", "Discount (INR)", "Revenue to Date (INR)"])
fact.insert(0, "Customer ID", [f"KC{i+1:05d}" for i in range(len(fact))])
assert len(fact) == N_FACT and fact["Customer ID"].is_unique and (fact["Churn Date"].dropna() <= AS_OF).all()

# ------------------------------------------------------------------ ChannelSpend (month x channel)
fact["_m"] = fact["Signup Date"].dt.to_period("M").dt.to_timestamp()
cnt = fact.groupby(["_m", "Channel ID"]).size()
cnt_nc = fact[fact["Coupon Code"] == "No coupon"].groupby(["_m", "Channel ID"]).size()
SEAS_COST = {10: 1.25, 11: 1.25, 12: 1.10, 3: 1.05}
sp = []
for m in months:
    for cid in ch["Channel ID"]:
        c = CH[cid]; n = int(cnt.get((m, cid), 0)); n_nc = int(cnt_nc.get((m, cid), 0))
        g = CAC_GROWTH[c["Channel Group"]] ** ((m - months[0]).days / 365.25)
        if cid == "CH08":
            spend = round(160000 * (1.10 ** (m.year - 2023)) * rng.uniform(0.92, 1.08), -2)        # content team: fixed cost
        elif cid == "CH04":
            # agents: a fixed monthly salary bill plus commission per customer signed
            spend = round(68000 * (1.08 ** (m.year - 2023)) * rng.uniform(0.95, 1.05) + 0.45 * c["cac"] * g * n_nc, -2)
        else:
            # coupon sign-ups add few extra clicks: their acquisition cost is mostly the discount, not media spend
            spend = round(c["cac"] * g * SEAS_COST.get(m.month, 1.0) * (n_nc + 0.12 * (n - n_nc)) * rng.lognormal(0, 0.10), -2)
        trials = int(round(n / c["conv"] * rng.uniform(0.9, 1.1))) if n else int(rng.integers(0, 4))
        trials = max(trials, n)
        leads = int(round(trials / rng.uniform(0.30, 0.50)))
        sp.append([m, cid, spend, leads, trials])
spend = pd.DataFrame(sp, columns=["Month Start", "Channel ID", "Spend (INR)", "Leads", "Trials"])

# ------------------------------------------------------------------ Targets (month x channel): plans cannot foresee the coupon
stretch = {(y, c): rng.uniform(0.92, 1.08) for y in (2023, 2024, 2025) for c in ch["Channel ID"]}
budget_f = {(y, c): rng.uniform(0.90, 1.08) for y in (2023, 2024, 2025) for c in ch["Channel ID"]}
sa = spend.set_index(["Month Start", "Channel ID"])["Spend (INR)"]
tg = []
for m in months:
    for cid in ch["Channel ID"]:
        s_ = stretch[(m.year, cid)]
        tg.append([m, cid, int(round(cnt_nc.get((m, cid), 0) * s_ * rng.uniform(0.88, 1.12))), round(sa[(m, cid)] * budget_f[(m.year, cid)] * rng.uniform(0.90, 1.10), -3)])
targets = pd.DataFrame(tg, columns=["Month Start", "Channel ID", "Target New Customers", "Budget (INR)"])
fact = fact.drop(columns=["_m"])

kpi = pd.DataFrame([
    ["LTV:CAC", "Higher is better", 3.0, 1.0, "Business judgement: 3x is the common SaaS benchmark; below 1x a customer is worth less than they cost"],
    ["CAC Payback (months)", "Lower is better", 12, 24, "Business judgement: recover acquisition cost within a year (good) or two (acceptable)"],
    ["Monthly Churn %", "Lower is better", 0.025, 0.045, "Business judgement for small-business SaaS in India"],
    ["Trial-to-Paid %", "Higher is better", 0.25, 0.15, "Business judgement for a 14-day free trial"],
    ["Target Achievement %", "Closer to or above 100% is better", 1.0, 0.9, "Business judgement: 90-100% of target new customers is a warning"],
    ["Budget Utilisation %", "Closer to 100% is better", 0.05, 0.10, "Business judgement: within +/-5% of budget is good, more than +/-10% is poor"],
], columns=["KPI", "Direction", "Good Threshold", "Warning Threshold", "Basis"])

chan_out = pd.DataFrame({"Channel ID": ch["Channel ID"], "Channel": ch["Channel"], "Channel Group": ch["Channel Group"],
                         "Cost Model": ch["Channel ID"].map(COST_MODEL), "Paid Media": np.where(ch["Channel Group"] == "Paid Digital", "Yes", "No")})
seg_out = seg[["Segment ID", "Segment"]].copy()
seg_out["Typical Business"] = ["Neighbourhood grocery, general store", "Retail chemist", "Restaurant, cafe, cloud kitchen", "Clothing, footwear, boutique",
                               "Mobile, electronics, appliances", "Salon, clinic, repair, coaching"]
geo_out = geo.drop(columns=["w"])
for name, df in [("Customers", fact), ("Channels", chan_out), ("Plans", plans), ("Segments", seg_out), ("Geography", geo_out),
                 ("ChannelSpend", spend), ("Targets", targets), ("KPIThresholds", kpi)]:
    df.to_csv(OUT / f"{name}.csv", index=False)

# ------------------------------------------------------------------ sanity print
f = fact.merge(plans[["Plan ID", "Gross Margin %"]]).merge(chan_out[["Channel ID", "Channel"]])
f["GP"] = f["Revenue to Date (INR)"] * f["Gross Margin %"]; f["Y"] = f["Signup Date"].dt.year; f["churned"] = f["Status"] == "Churned"
S = spend.merge(chan_out[["Channel ID", "Channel"]]); S["Y"] = S["Month Start"].dt.year


def agg(g, sp_):
    n = len(g); cm = g["Months Active"].sum(); churn = g["churned"].sum() / cm; arpu = g["Revenue to Date (INR)"].sum() / cm
    gm = g["GP"].sum() / g["Revenue to Date (INR)"].sum(); ltv = arpu * gm / churn; cac = sp_ / n
    return pd.Series({"cust": n, "spend": sp_, "cac": cac, "churn": churn, "arpu": arpu, "ltv": ltv, "ltv_cac": ltv / cac if cac else np.nan,
                      "payback": cac / (arpu * gm), "roi": (g["GP"].sum() - sp_) / sp_, "rev": g["Revenue to Date (INR)"].sum()})


pd.set_option("display.width", 250); pd.set_option("display.max_columns", 30); pd.set_option("display.float_format", lambda v: f"{v:,.3f}")
print("rows", len(fact), "| coupon", (fact["Coupon Code"] == "DIWALI70").sum(), "| churned", f["churned"].mean().round(3))
print(pd.DataFrame({y: agg(f[f.Y == y], S.loc[S.Y == y, "Spend (INR)"].sum()) for y in (2023, 2024, 2025)}).T)
print(pd.DataFrame({c: agg(f[f.Channel == c], S.loc[S.Channel == c, "Spend (INR)"].sum()) for c in chan_out["Channel"]}).T)
print("overall", agg(f, S["Spend (INR)"].sum()).round(3).to_dict())
rv = f["Revenue to Date (INR)"].sort_values(ascending=False); print("top20% rev share", round(rv.head(2000).sum() / rv.sum(), 3))
print("monthly signups", f.groupby(f["Signup Date"].dt.month).size().to_dict())
el = f[f["Signup Date"] <= "2025-06-30"]; el = el.assign(s6=el["Months Active"] >= 6)
b = el.groupby("Days to First Invoice").agg(n=("s6", "size"), s=("s6", "mean")); b = b[b.n >= 30]
print("P4 r", round(np.corrcoef(b.index, b.s)[0, 1], 3), "n", len(b), b.s.round(2).to_dict())
pd_ = S[S["Channel ID"].isin(["CH01", "CH02", "CH03"])].groupby("Y")["Spend (INR)"].sum() / f[f["Channel ID"].isin(["CH01", "CH02", "CH03"])].groupby("Y").size()
print("paid digital CAC", pd_.round(0).to_dict())
for lab, q in [("pre", f[(f["Signup Date"] < ONBOARD) & (f["Signup Date"] >= "2023-07-01")]), ("post", f[(f["Signup Date"] >= ONBOARD) & (f["Signup Date"] < "2025-07-01")])]:
    q = q[q["Coupon Code"] == "No coupon"]
    print(lab, "median days", q["Days to First Invoice"].median(), "3m churn", round(((q["Months Active"] <= 3) & q.churned).mean(), 3))
cp = el[el["Coupon Code"] == "DIWALI70"]; nc = el[(el["Coupon Code"] == "No coupon") & el["Channel ID"].isin(["CH01", "CH02"])]
print("6m survival coupon", round(cp.s6.mean(), 3), "vs", round(nc.s6.mean(), 3))
