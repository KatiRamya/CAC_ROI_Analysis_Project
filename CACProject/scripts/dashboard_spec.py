"""Single source of truth for the Power BI page design (mock-ups, design markdown, report tables)."""
SLICERS_ALL = ["'Date'[Year]", "Channels[Channel]", "Plans[Plan]", "Geography[Region]"]

PAGES = [
    {"no": 1, "name": "Executive Overview", "bqs": "BQ1, BQ7",
     "purpose": "Headline view for management: six KPI cards with change versus last year, new customers against target by month, "
                "CAC by month, the spend mix by channel, and customers and spend by year.",
     "slicers": SLICERS_ALL,
     "visuals": [
         ("6 x Card (new card visual)", "Customers, Marketing Spend, CAC, LTV:CAC, CAC Payback (months), Realised ROI %",
          "Reference label: Customers vs LY Label; LTV:CAC card colour: LTV:CAC Colour; payback card colour: Payback Colour"),
         ("Line and clustered column chart", "X: 'Date'[Month Year]; Column: Customers; Line: Target New Customers", "Tooltip: Target Achievement %, CAC"),
         ("Line chart", "X: 'Date'[Month Year]; Y: CAC", "Tooltip: Marketing Spend, Customers"),
         ("Donut chart", "Legend: Channels[Channel]; Values: Marketing Spend", "Detail labels: category, % of total"),
         ("Clustered column chart", "X: 'Date'[Year]; Y: Customers (and Marketing Spend in a second visual)", "Edit interactions: Year slicer -> None; tooltip Customers YoY %"),
     ]},
    {"no": 2, "name": "Channel Economics", "bqs": "BQ2, BQ3",
     "purpose": "What a customer costs in each channel, what they are worth, how fast the spend pays back, and how cheap acquisition "
                "compares with customer quality.",
     "slicers": SLICERS_ALL,
     "visuals": [
         ("Clustered bar chart", "Y: Channels[Channel]; X: LTV:CAC", "Constant lines at 1x and 3x; bar colour: LTV:CAC Colour"),
         ("Scatter chart", "Details: Channels[Channel]; X: CAC; Y: Monthly Churn %; Size: Customers", "Shows the cheap-CAC trap (low CAC, high churn)"),
         ("Clustered bar chart", "Y: Channels[Channel]; X: CAC Payback (months)", "Bar colour: Payback Colour"),
         ("Table (channel scorecard)", "Channels[Channel], Customers, Marketing Spend, CAC, Trial-to-Paid %, Monthly Churn %, LTV, LTV:CAC, Realised ROI %, Channel LTV:CAC Rank",
          "Conditional formatting on LTV:CAC and Realised ROI %"),
     ]},
    {"no": 3, "name": "Activation and Retention", "bqs": "BQ4, BQ5",
     "purpose": "How quickly customers send their first invoice, how that predicts survival, and what the July 2024 WhatsApp onboarding changed.",
     "slicers": SLICERS_ALL + ["'Date'[Onboarding Period]", "Segments[Segment]"],
     "visuals": [
         ("4 x Card", "Avg Days to First Invoice, 6-Month Survival %, Monthly Churn %, Active Customers", "-"),
         ("Clustered column chart", "X: Customers[Activation Band]; Y: 6-Month Survival %", "Survival falls as activation slows"),
         ("Line chart", "X: 'Date'[Year Quarter]; Y: Avg Days to First Invoice", "Constant line at Jul 2024 (onboarding launch)"),
         ("Clustered column chart", "X: 'Date'[Onboarding Period]; Y: Monthly Churn %, 6-Month Survival % (two visuals)", "Before vs after the programme"),
         ("Matrix", "Rows: Segments[Segment]; Values: Customers, Monthly Churn %, 6-Month Survival %, ARPU", "Data bars on Monthly Churn %"),
     ]},
    {"no": 4, "name": "Revenue Concentration and Plans", "bqs": "BQ6",
     "purpose": "How concentrated revenue is across customers, and how plans and store counts drive it.",
     "slicers": SLICERS_ALL + ["Customers[Pareto Class]", "Customers[Store Band]"],
     "visuals": [
         ("Line chart (Pareto)", "X: Customers[Revenue Rank]; Y: cumulative % of Revenue to Date (visual calculation RUNNINGSUM / COLLAPSEALL)",
          "Reference lines at 80% and at the top 20% of customers; no second axis"),
         ("Clustered bar chart", "Y: Plans[Plan]; X: Revenue to Date (and Customers in a second visual)", "Data labels on"),
         ("Table (top 10 customers)", "Customers[Customer ID], Channels[Channel], Plans[Plan], Customers[Stores], Revenue to Date, Customers[Status]",
          "Drill-through source to Customer Details"),
         ("Donut chart", "Legend: Customers[Pareto Class]; Values: Customers", "Shows how few customers make class A"),
     ]},
    {"no": 5, "name": "Targets, Cities and Coupons", "bqs": "BQ7, BQ8",
     "purpose": "Customers and spend against target and budget by channel, customers and churn by city, and the quality of the DIWALI70 coupon cohort.",
     "slicers": SLICERS_ALL + ["Customers[Coupon Code]"],
     "visuals": [
         ("4 x Card", "Target Achievement %, Budget Utilisation %, Discount Given, Customers (filter: Coupon Code = DIWALI70)", "-"),
         ("Map (bubble)", "Location: Geography[Location] (or Latitude / Longitude); Size: Customers; Colour: Monthly Churn %", "Tooltip: ARPU, City Customers Rank"),
         ("Clustered bar chart", "Y: Channels[Channel]; X: Target Achievement %", "Constant lines at 90% and 100%"),
         ("Clustered bar chart", "Y: Channels[Channel]; X: Budget Utilisation %", "Constant lines at 95% and 105%"),
         ("Clustered column chart", "X: Customers[Coupon Code] (filter: Google Search, Meta Ads); Y: 6-Month Survival %", "Tooltip: Monthly Churn %, ARPU"),
     ]},
]

DRILL_TOOLTIP = [
    ("Drill-through page: Customer Details", "Drill-through field: Customers[Customer ID]. Cards: Revenue to Date, Gross Profit to Date, Months Active, "
     "Days to First Invoice, Status. A table of the customer's channel, plan, segment, city, stores, coupon and sign-up date. "
     "A Back button returns to the source page automatically."),
    ("Tooltip page: Channel Tooltip", "Page size: Tooltip; Page information > Allow use as tooltip = On. Shows Customers, CAC, LTV, LTV:CAC and "
     "CAC Payback (months) for the channel under the cursor (Format > Tooltips > Type: Report page) on every channel chart."),
]
