# Dashboard page design - Customer Acquisition Cost and ROI Analysis

Canvas: 16:9 (1280 x 720). Theme: `06_CAC_ROI_Theme.json` (View > Themes > Browse for themes).
Every page: navy header with the **Report Title** measure, synced slicers on the right, a KPI row, then four visuals. Reference renders are in `/screens`.
Note: Marketing Spend, CAC, LTV:CAC, payback and ROI follow the Channel and Date slicers only - spend is not recorded by plan, segment or city.

## Page 1 - Executive Overview  (BQ1, BQ7)

Headline view for management: six KPI cards with change versus last year, new customers against target by month, CAC by month, the spend mix by channel, and customers and spend by year.

**Slicers:** 'Date'[Year], Channels[Channel], Plans[Plan], Geography[Region]

| # | Visual | Fields | Formatting / notes |
|---|---|---|---|
| 1 | 6 x Card (new card visual) | Customers, Marketing Spend, CAC, LTV:CAC, CAC Payback (months), Realised ROI % | Reference label: Customers vs LY Label; LTV:CAC card colour: LTV:CAC Colour; payback card colour: Payback Colour |
| 2 | Line and clustered column chart | X: 'Date'[Month Year]; Column: Customers; Line: Target New Customers | Tooltip: Target Achievement %, CAC |
| 3 | Line chart | X: 'Date'[Month Year]; Y: CAC | Tooltip: Marketing Spend, Customers |
| 4 | Donut chart | Legend: Channels[Channel]; Values: Marketing Spend | Detail labels: category, % of total |
| 5 | Clustered column chart | X: 'Date'[Year]; Y: Customers (and Marketing Spend in a second visual) | Edit interactions: Year slicer -> None; tooltip Customers YoY % |

## Page 2 - Channel Economics  (BQ2, BQ3)

What a customer costs in each channel, what they are worth, how fast the spend pays back, and how cheap acquisition compares with customer quality.

**Slicers:** 'Date'[Year], Channels[Channel], Plans[Plan], Geography[Region]

| # | Visual | Fields | Formatting / notes |
|---|---|---|---|
| 1 | Clustered bar chart | Y: Channels[Channel]; X: LTV:CAC | Constant lines at 1x and 3x; bar colour: LTV:CAC Colour |
| 2 | Scatter chart | Details: Channels[Channel]; X: CAC; Y: Monthly Churn %; Size: Customers | Shows the cheap-CAC trap (low CAC, high churn) |
| 3 | Clustered bar chart | Y: Channels[Channel]; X: CAC Payback (months) | Bar colour: Payback Colour |
| 4 | Table (channel scorecard) | Channels[Channel], Customers, Marketing Spend, CAC, Trial-to-Paid %, Monthly Churn %, LTV, LTV:CAC, Realised ROI %, Channel LTV:CAC Rank | Conditional formatting on LTV:CAC and Realised ROI % |

## Page 3 - Activation and Retention  (BQ4, BQ5)

How quickly customers send their first invoice, how that predicts survival, and what the July 2024 WhatsApp onboarding changed.

**Slicers:** 'Date'[Year], Channels[Channel], Plans[Plan], Geography[Region], 'Date'[Onboarding Period], Segments[Segment]

| # | Visual | Fields | Formatting / notes |
|---|---|---|---|
| 1 | 4 x Card | Avg Days to First Invoice, 6-Month Survival %, Monthly Churn %, Active Customers | - |
| 2 | Clustered column chart | X: Customers[Activation Band]; Y: 6-Month Survival % | Survival falls as activation slows |
| 3 | Line chart | X: 'Date'[Year Quarter]; Y: Avg Days to First Invoice | Constant line at Jul 2024 (onboarding launch) |
| 4 | Clustered column chart | X: 'Date'[Onboarding Period]; Y: Monthly Churn %, 6-Month Survival % (two visuals) | Before vs after the programme |
| 5 | Matrix | Rows: Segments[Segment]; Values: Customers, Monthly Churn %, 6-Month Survival %, ARPU | Data bars on Monthly Churn % |

## Page 4 - Revenue Concentration and Plans  (BQ6)

How concentrated revenue is across customers, and how plans and store counts drive it.

**Slicers:** 'Date'[Year], Channels[Channel], Plans[Plan], Geography[Region], Customers[Pareto Class], Customers[Store Band]

| # | Visual | Fields | Formatting / notes |
|---|---|---|---|
| 1 | Line chart (Pareto) | X: Customers[Revenue Rank]; Y: cumulative % of Revenue to Date (visual calculation RUNNINGSUM / COLLAPSEALL) | Reference lines at 80% and at the top 20% of customers; no second axis |
| 2 | Clustered bar chart | Y: Plans[Plan]; X: Revenue to Date (and Customers in a second visual) | Data labels on |
| 3 | Table (top 10 customers) | Customers[Customer ID], Channels[Channel], Plans[Plan], Customers[Stores], Revenue to Date, Customers[Status] | Drill-through source to Customer Details |
| 4 | Donut chart | Legend: Customers[Pareto Class]; Values: Customers | Shows how few customers make class A |

## Page 5 - Targets, Cities and Coupons  (BQ7, BQ8)

Customers and spend against target and budget by channel, customers and churn by city, and the quality of the DIWALI70 coupon cohort.

**Slicers:** 'Date'[Year], Channels[Channel], Plans[Plan], Geography[Region], Customers[Coupon Code]

| # | Visual | Fields | Formatting / notes |
|---|---|---|---|
| 1 | 4 x Card | Target Achievement %, Budget Utilisation %, Discount Given, Customers (filter: Coupon Code = DIWALI70) | - |
| 2 | Map (bubble) | Location: Geography[Location] (or Latitude / Longitude); Size: Customers; Colour: Monthly Churn % | Tooltip: ARPU, City Customers Rank |
| 3 | Clustered bar chart | Y: Channels[Channel]; X: Target Achievement % | Constant lines at 90% and 100% |
| 4 | Clustered bar chart | Y: Channels[Channel]; X: Budget Utilisation % | Constant lines at 95% and 105% |
| 5 | Clustered column chart | X: Customers[Coupon Code] (filter: Google Search, Meta Ads); Y: 6-Month Survival % | Tooltip: Monthly Churn %, ARPU |

## Drill-through and tooltip pages

- **Drill-through page: Customer Details:** Drill-through field: Customers[Customer ID]. Cards: Revenue to Date, Gross Profit to Date, Months Active, Days to First Invoice, Status. A table of the customer's channel, plan, segment, city, stores, coupon and sign-up date. A Back button returns to the source page automatically.
- **Tooltip page: Channel Tooltip:** Page size: Tooltip; Page information > Allow use as tooltip = On. Shows Customers, CAC, LTV, LTV:CAC and CAC Payback (months) for the channel under the cursor (Format > Tooltips > Type: Report page) on every channel chart.

## Interactivity checklist

1. View > Sync slicers: sync Year, Channel, Plan and Region across all five pages.
2. Format > Edit interactions: KPI cards filter only; the 'by year' charts ignore the Year slicer.
3. Coupon Code slicer on Page 5: compare DIWALI70 with No coupon.
4. Drill-through: right-click a customer (Page 4 table) > Drill through > Customer Details.
5. Report-page tooltip: Channel Tooltip on every channel chart.
6. Conditional formatting: LTV:CAC Colour and Payback Colour (Format > Field value); red bars for negative Realised ROI %.
