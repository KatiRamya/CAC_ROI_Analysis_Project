# Customer Acquisition Cost and ROI Analysis - 10-Day Trainer Plan

**Programme:** Teks Academy Data Analytics mini project | **Tools:** Microsoft Excel + Power BI Desktop
**Company (fictional):** Khata Cloud, a Pune-based GST billing SaaS for small Indian businesses | **Data:** 10,000 paying customers acquired Jan 2023 - Dec 2025 through 8 channels, revenue to 31-Dec-2025, monthly spend / leads / trials / targets per channel, 20 Indian cities, INR
**Session length assumed:** 3 hours per day (about 1 hour demo, 2 hours guided student work). Adjust the timings to your batch.

The project follows CRISP-DM. Each day ends with a **deliverable** (something students hand in or show) and a **checkpoint** (a number or behaviour the trainer checks before moving on). Checkpoint numbers come from the dataset, so if a student's number differs, something in their work is wrong.

| Day | Theme | CRISP-DM phase | Report chapter |
|---|---|---|---|
| 1 | Business understanding and unit economics | Business Understanding | 1, 2 |
| 2 | Understanding the data in Excel | Data Understanding | 3, 4 |
| 3 | Power Query: loading and cleaning | Data Preparation | 5 |
| 4 | Power Query: margin merge, bands and the survival flag | Data Preparation | 5 |
| 5 | Data model: star schema, Date table, TREATAS tables | Modelling | 6 |
| 6 | DAX I: CAC, ARPU, churn, LTV, payback, ROI | Modelling | 6 |
| 7 | DAX II: time intelligence, targets, ranking, unit tests | Modelling / Evaluation | 6, 9 |
| 8 | Exploratory data analysis (BQ1-BQ8) | Evaluation | 7 |
| 9 | Dashboard build and interactivity | Deployment | 8 |
| 10 | Validation, recommendations, report and viva | Evaluation / Deployment | 9, 10 |

---

## Day 1 - Business understanding and unit economics
**Goal:** Students understand how a subscription business pays for growth, the vocabulary of unit economics and the eight business questions before touching any tool.

**Topics**
- Acquisition channels: paid ads, field sales, partners, referrals, events, organic; the funnel lead -> trial -> paying customer.
- CAC = spend / new customers; ARPU = revenue / customer-months; monthly churn = churned / customer-months.
- LTV = ARPU x gross margin / monthly churn; LTV:CAC (3x benchmark); CAC payback = CAC / (ARPU x gross margin); realised ROI.
- Four types of analytics; CRISP-DM overview.

**Student tasks**
1. Read the README sheet of `CAC_ROI_Data.xlsx` and ten random rows of tblCustomers.
2. Work an example by hand: CAC ₹5,000, ARPU ₹900, gross margin 80%, churn 4% -> LTV ₹18,000, LTV:CAC 3.6, payback 6.9 months.
3. In groups, rewrite the eight business questions (Table 1.1) in their own words and name a stakeholder for each.

**Deliverable:** Draft of Chapter 1 (background, problem statement, objectives, BQ table).
**Checkpoint:** Every student can explain why a channel with the lowest CAC can still be the worst channel, and why churn is divided by customer-months, not by customers.

---

## Day 2 - Understanding the data in Excel
**Goal:** Students know every table, key and column, and can reproduce control totals with Excel formulas.

**Topics**
- Fact vs dimension vs lookup tables; why spend sits in a separate month x channel table.
- Named Excel Tables (tblXxx) and why Power Query loads them by name.
- Data_Dictionary sheet; data-quality dimensions; the meaning of a blank Churn Date.
- Validation sheet: SUM, SUMIFS, COUNTIF, COUNTIFS, SUMPRODUCT; how the OK/CHECK status works.

**Student tasks**
1. Write these formulas themselves: total customers, churned customers (COUNTIF), customer-months (SUM), total spend, CAC, customers in 2025 (COUNTIFS on dates), revenue rule check (SUMPRODUCT of Fee x Months - Discount), orphan Plan IDs.
2. Build a pivot table of customers and revenue by Channel ID and Plan ID.
3. Fill in the data-quality table (DQ1-DQ12) with their own results.

**Deliverable:** Chapter 4 sections 4.1-4.4 (dataset overview, dictionary, data-quality table).
**Checkpoint:** Customers = **10,000**, Churned = **4,159**, Customer-Months = **105,057**, Spend = **₹51,424,500**, CAC = **₹5,142.45**, Revenue to Date = **₹104,431,446.70**. Validation sheet shows **63 / 63 OK**.

---

## Day 3 - Power Query: loading and cleaning
**Goal:** All eight tables load into Power BI through one FilePath parameter with correct data types.

**Topics**
- Power BI Desktop tour; Get Data vs Blank Query + Advanced Editor.
- Parameters (Manage Parameters); the Source_Workbook helper query; disabling load.
- Data types (whole number, currency, percentage, date, text); keeping blank Churn Dates (they mean "still active").
- Text.Trim, Table.SelectRows (blank rows), Table.Distinct (unique keys).

**Student tasks**
1. Create FilePath and Source_Workbook (Appendix A, queries 1-2).
2. Create the Channels, Plans, Segments, Geography (with Location), ChannelSpend, Targets and KPIThresholds queries.
3. Change FilePath to a wrong folder, see the error, and fix it.

**Deliverable:** .pbix with the seven dimension / lookup queries loaded.
**Checkpoint (row counts):** Channels **8**, Plans **3**, Segments **6**, Geography **20**, ChannelSpend **288**, Targets **288**, KPIThresholds **6**.

---

## Day 4 - Power Query: margin merge, bands and the survival flag
**Goal:** Students build the fact query with a merge and derived columns, and understand right-censoring.

**Topics**
- Merge Queries (left outer join) and Expand: bring the plan Gross Margin % into Customers; Gross Profit to Date.
- Conditional columns with sortable band labels (Activation, Tenure, Store bands); Is Churned as 1/0.
- Right-censoring: customers who joined after 30-Jun-2025 cannot have stayed six months yet -> "Not yet eligible".

**Student tasks**
1. Build the Customers query (Appendix A, query 10).
2. Close & Apply.

**Deliverable:** Chapter 5 (cleaning steps table, derived columns table, M code).
**Checkpoint:** Customers has **10,000** rows; Gross Profit to Date = **₹8.36 Cr**; **8,085** customers are eligible for 6-month survival; 6-Month Survival % = **75.0%**.

---

## Day 5 - Data model: star schema, Date table and TREATAS tables
**Goal:** A correct star schema with an active Date relationship, and an understanding of why spend has no relationship.

**Topics**
- Model view; one-to-many relationships; single-direction filtering.
- Why ChannelSpend and Targets (month x channel) have no relationship, and why CAC cannot be sliced by plan or city.
- DAX Date table (CALENDAR + ADDCOLUMNS), Mark as date table, Sort by column; Season and Onboarding Period columns.
- Calculated columns vs measures; context transition (CALCULATE inside a calculated column).

**Student tasks**
1. Create the five relationships in Table 6.1.
2. Create the Date table and sort Month / Month Year correctly.
3. Create Customers[Revenue Rank] and Customers[Pareto Class] (the two Channels columns come on Day 6, after the measures).

**Deliverable:** Model view screenshot matching Fig 6.1; Chapter 6 sections 6.1-6.2.
**Checkpoint:** Date table has **1,096** rows (2023-2025); **3,701** customers are in Pareto class A.

---

## Day 6 - DAX I: CAC, ARPU, churn, LTV, payback and ROI
**Goal:** Students create the unit-economics measures and understand TREATAS and DIVIDE.

**Topics**
- The _Measures table; naming; format strings; display folders.
- Marketing Spend with TREATAS ( VALUES ( Channels[Channel ID] ) ... ) and TREATAS ( VALUES ( 'Date'[Date] ) ... ).
- Building measures on measures: CAC -> LTV -> LTV:CAC -> payback.
- DAX query view: DEFINE MEASURE, Run, **Update model with changes**, /// descriptions.

**Student tasks**
1. Type Customers, Marketing Spend, CAC and LTV by hand.
2. Create the rest with `04_DAX_Query_View_Create_All_Measures.dax` (run first, then Update model with changes).
3. Create Channels[Channel LTV:CAC] and Channels[Channel Status].
4. Build a test matrix: Channel x Customers, CAC, Monthly Churn %, LTV, LTV:CAC.

**Deliverable:** All 40 measures in six display folders; channel matrix screenshot.
**Checkpoint:** ARPU = **₹994.05**, Monthly Churn % = **3.959%**, LTV = **₹20,092.07**, LTV:CAC = **3.9071**, CAC Payback = **6.47** months, Realised ROI % = **62.50%**; exactly **1** channel (Events & Trade Shows) has Channel Status = "Loses money (LTV < CAC)".

---

## Day 7 - DAX II: time intelligence, targets, ranking and unit tests
**Goal:** Students understand filter context well enough to explain every time-intelligence and target measure, and prove their model with unit tests.

**Topics**
- SAMEPERIODLASTYEAR, TOTALYTD, DATESINPERIOD; why the Date table must be marked.
- Targets with TREATAS; Target Achievement % and Budget Utilisation %.
- RANKX with ALLSELECTED and ISINSCOPE; LOOKUPVALUE for thresholds; dynamic titles and colour measures.
- Unit testing a model: expected value vs actual value, tolerance, PASS / FAIL.

**Student tasks**
1. Put Customers, Customers LY, Customers YoY %, CAC, CAC YoY % and Target Achievement % in a matrix by Year and check 2025 by hand.
2. Run `05_DAX_Unit_Tests.dax` in DAX query view. Fix anything that fails.
3. Copy the Actual column into the Power BI column of the reconciliation table (Table 9.1).

**Deliverable:** Unit-test result screenshot (all PASS) and completed Table 9.1.
**Checkpoint:** **47 / 47 PASS.** Customers 2025 = **4,277**, Customers LY (2025) = **3,513**, Customers YoY % 2025 = **21.7%**, CAC 2025 = **₹5,512** (2024: ₹4,661).

---

## Day 8 - Exploratory data analysis (BQ1-BQ8)
**Goal:** Students answer each business question with a chart and a two-to-three sentence interpretation that quotes numbers.

**Topics**
- Choosing a chart by the question: trend (line/column), ranking (bar), relationship (scatter), before/after, survival curve.
- Writing an insight: what, how much, compared with what, so what.
- Correlation is not causation; cohorts and right-censoring; why realised ROI is low for young cohorts.

**Student tasks** - build one visual per question and write the interpretation (Chapter 7):
BQ1 customers, spend and paid CAC by year (with and without the coupon), seasonal index; BQ2 LTV:CAC, realised ROI and payback by channel, ROI by sign-up year; BQ3 CAC vs monthly churn scatter; BQ4 six-month survival by days to first invoice; BQ5 median days and 3-month churn by quarter; BQ6 revenue Pareto and revenue by plan; BQ7 target achievement and budget utilisation by channel; BQ8 survival curve of coupon vs non-coupon customers.

**Deliverable:** Chapter 7 draft with 10 charts and interpretations.
**Checkpoint:** see the answer key below. Students should reach the same eight findings without being told them.

---

## Day 9 - Dashboard build and interactivity
**Goal:** A five-page dashboard that follows the design in Chapter 8 and `07_Dashboard_Page_Design.md`.

**Topics**
- Applying a theme JSON; canvas 16:9; consistent header, slicer and KPI row on every page.
- Card visual with reference label; conditional formatting by field value (LTV:CAC Colour, Payback Colour).
- Sync slicers, Edit interactions, drill-through page, report-page tooltip, Coupon Code slicer.
- Design principles: one message per chart, labels over legends, no dual axes, customers always blue and spend always orange.

**Student tasks:** build pages 1-5, the hidden Customer Details drill-through page and the Channel Tooltip page.
**Deliverable:** Final .pbix and five page screenshots for Chapter 8.
**Checkpoint:** With Year = 2025, Page 1 shows Customers **4,277** with "▲ 21.7% vs last year", Marketing Spend **₹2.36 Cr**, CAC **₹5,512**, LTV:CAC **4.62x** and Realised ROI **-15.6%** (negative because 2025 customers have paid for only a few months).

---

## Day 10 - Validation, recommendations, report and viva
**Goal:** Students finish the report, defend their numbers and present recommendations.

**Topics**
- Reconciliation: Excel vs Python vs Power BI; what to do when numbers do not match.
- Turning findings into recommendations: action, evidence, expected benefit; marking business judgements (3x benchmark, 12-month payback, "first invoice within 2 days" target) as judgements, not findings.
- Report formatting rules (captions, TOC / LOF / LOT, page numbering) and presentation tips.

**Student tasks:** finish Chapters 9-10, update TOC / LOF / LOT page numbers, prepare a 10-minute presentation (problem, approach, 3 key findings, 3 recommendations, live demo).
**Deliverable:** Report (.docx and .pdf), .pbix, presentation.
**Checkpoint (viva questions):**
1. Meta has the lowest paid CAC. Why is it the weakest paid channel?
2. Why does the CAC measure not change when you filter by Plan or City?
3. Why is monthly churn divided by customer-months and not by customers?
4. Realised ROI for 2025 sign-ups is negative. Does that mean 2025 marketing failed?
5. Your activation chart shows r = -0.90. Does fast activation cause retention? How would you test it?
6. Blended CAC fell in 2024. Was acquisition really cheaper that year?
7. A unit test fails by a small amount. Name three likely causes.

---

## Trainer answer key - deliberate patterns built into the data
These patterns were programmed into `01_generate_data.py` (see the comments at the top of the script). Students should *discover* them; do not hand this list out.

| # | Pattern | What students should find |
|---|---|---|
| P1 | Growth with rising paid CAC | Customers 2,210 -> 3,513 -> 4,277; spend ₹1.15 Cr -> ₹1.64 Cr -> ₹2.36 Cr; paid digital CAC excl. coupon ₹4,353 -> ₹5,102 -> ₹5,646 (with coupon, 2024 looks cheaper: ₹3,851) |
| P2 | Seasonality | Sign-up index (coupon excluded): March 140, April 127; October 68, November 67 |
| P3 | Loss-making channel | Events & Trade Shows: CAC ₹20,523, LTV ₹17,098, LTV:CAC 0.83, payback 22.4 months, realised ROI -58% |
| P4 | Strong negative correlation | Days to first invoice vs 6-month survival: r = -0.90 (n = 27 day values); survival 93% at 0-1 days -> 39% at 31-45 days |
| P5 | Pareto concentration | Top 20% of customers = 61.8% of revenue; 3,701 customers in class A; Pro LTV ₹64,039 vs Starter ₹6,297 |
| P6 | Cheap-CAC trap | Meta: lowest paid CAC ₹3,446 but churn 9.41%/month, LTV:CAC 1.76 (worst paid digital); CA partners: CAC ₹4,110, LTV:CAC 19.0 |
| P7 | Step change (WhatsApp onboarding, 1-Jul-2024) | 12 months before vs after (coupon excluded): median days to first invoice 9 -> 4; churned within 3 months 21.5% -> 10.4%; monthly churn 4.23% -> 3.01% |
| P8 | Outlier group (DIWALI70 coupon) | 480 customers, 60% via Meta; Meta CAC Oct-Nov 2024 ₹1,600 vs ₹3,931 (2023); 32% churned in month 4; 6-month survival 32% vs 69% |

Also visible (consequences of the rules above, not separately programmed as patterns): restaurants churn most (5.43%/month) and pharmacies least (2.87%); customers with 4+ stores churn about half as fast as single-store customers; realised ROI is 165% for 2023 sign-ups but negative for 2025 sign-ups (they have not had time to pay back); Meta and Google beat their customer targets most while Field Sales fell short.

## Common student errors and fixes
| Symptom | Likely cause | Fix |
|---|---|---|
| Marketing Spend is the grand total on every row | Missing TREATAS, or ChannelSpend columns on the axis | Use Channels[Channel] and 'Date' columns on axes; check the measure |
| CAC is the same for every plan or city | Expected: spend is only known by channel and month | Explain it; show CAC only by channel and time |
| Monthly churn far too high (around 40%) | Churned / Customers instead of Churned / Customer-Months | Use [Customer-Months] in the denominator |
| Recent months look like great retention | Right-censoring ignored | Use the 6M Survival column ("Not yet eligible") |
| Gross Profit blank | Customers created before Plans, or merge on the wrong key | Create Plans first; merge on Plan ID |
| Channel LTV:CAC column errors | Calculated column created before the measures | Create the measures first |
| Customers LY / YoY blank | Using Customers[Signup Date] on axes instead of 'Date' columns | Always use 'Date'[Year], 'Date'[Month Year] |
| Unit test fails by a tiny amount | Decimal vs whole number type, or rounding in Power Query | Check data types in Power Query (Appendix A) |
| Refresh error after copying the project | FilePath still points to the old folder | Home > Transform data > Edit parameters |

## Assessment rubric (100 marks)
| Area | Marks | What earns full marks |
|---|---|---|
| Data understanding and quality (Ch 4) | 10 | Complete dictionary, 12 DQ checks with real results |
| Power Query (Ch 5) | 15 | All queries, correct types, margin merge, bands, survival flag (8,085 eligible) |
| Data model and DAX (Ch 6) | 20 | Correct star schema, Date table, TREATAS measures, 40 measures, 47/47 unit tests PASS |
| EDA and insights (Ch 7) | 20 | One clear chart per BQ, interpretations quote correct numbers |
| Dashboard (Ch 8) | 20 | Five pages, consistent layout, working slicers, drill-through, tooltip, conditional formatting |
| Recommendations, report and viva (Ch 9-10) | 15 | Evidence-based recommendations, judgements labelled, correct formatting, confident viva |
