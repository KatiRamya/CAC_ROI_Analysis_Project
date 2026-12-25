// =====================================================================================
//  Customer Acquisition Cost and ROI Analysis - Power Query (M) code for all queries
//  Power BI Desktop > Home > Transform data > (New Source > Blank Query) > Advanced Editor
//  Create the queries in this order and give each one exactly the name shown.
//  Queries marked "load disabled": right-click the query > untick "Enable load".
// =====================================================================================


// -------------------------------------------------------------------------------------
// 1. FilePath  (parameter)
//    Home > Manage Parameters > New Parameter
//    Name: FilePath | Type: Text | Current Value: full path of the Excel workbook
// -------------------------------------------------------------------------------------
"C:\CACProject\data\CAC_ROI_Data.xlsx" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]


// -------------------------------------------------------------------------------------
// 2. Source_Workbook  (helper query - load disabled)
// -------------------------------------------------------------------------------------
let
    Source = Excel.Workbook(File.Contents(FilePath), true, true)
in
    Source


// -------------------------------------------------------------------------------------
// 3. Channels  (dimension)
// -------------------------------------------------------------------------------------
let
    Source        = Source_Workbook{[Item = "tblChannels", Kind = "Table"]}[Data],
    ChangedTypes  = Table.TransformColumnTypes(Source, {
                        {"Channel ID", type text}, {"Channel", type text}, {"Channel Group", type text},
                        {"Cost Model", type text}, {"Paid Media", type text}}),
    Trimmed       = Table.TransformColumns(ChangedTypes, {{"Channel ID", Text.Trim, type text}}),
    Deduplicated  = Table.Distinct(Trimmed, {"Channel ID"})
in
    Deduplicated


// -------------------------------------------------------------------------------------
// 4. Plans  (dimension)
// -------------------------------------------------------------------------------------
let
    Source        = Source_Workbook{[Item = "tblPlans", Kind = "Table"]}[Data],
    ChangedTypes  = Table.TransformColumnTypes(Source, {
                        {"Plan ID", type text}, {"Plan", type text}, {"Monthly Price (INR)", Currency.Type},
                        {"Extra Store Price (INR)", Currency.Type}, {"Gross Margin %", Percentage.Type}, {"Stores Included", Int64.Type}}),
    Trimmed       = Table.TransformColumns(ChangedTypes, {{"Plan ID", Text.Trim, type text}}),
    Deduplicated  = Table.Distinct(Trimmed, {"Plan ID"})
in
    Deduplicated


// -------------------------------------------------------------------------------------
// 5. Segments  (dimension)
// -------------------------------------------------------------------------------------
let
    Source        = Source_Workbook{[Item = "tblSegments", Kind = "Table"]}[Data],
    ChangedTypes  = Table.TransformColumnTypes(Source, {
                        {"Segment ID", type text}, {"Segment", type text}, {"Typical Business", type text}}),
    Trimmed       = Table.TransformColumns(ChangedTypes, {{"Segment ID", Text.Trim, type text}}),
    Deduplicated  = Table.Distinct(Trimmed, {"Segment ID"})
in
    Deduplicated


// -------------------------------------------------------------------------------------
// 6. Geography  (dimension)
//    Derived: Location (helps the map visual find the right city)
// -------------------------------------------------------------------------------------
let
    Source        = Source_Workbook{[Item = "tblGeography", Kind = "Table"]}[Data],
    ChangedTypes  = Table.TransformColumnTypes(Source, {
                        {"Geo ID", type text}, {"City", type text}, {"State", type text},
                        {"Region", type text}, {"City Tier", type text},
                        {"Latitude", type number}, {"Longitude", type number}}),
    Trimmed       = Table.TransformColumns(ChangedTypes, {{"Geo ID", Text.Trim, type text}}),
    AddLocation   = Table.AddColumn(Trimmed, "Location",
                        each [City] & ", " & [State] & ", India", type text),
    Deduplicated  = Table.Distinct(AddLocation, {"Geo ID"})
in
    Deduplicated


// -------------------------------------------------------------------------------------
// 7. ChannelSpend  (lookup - no relationship; used through TREATAS in DAX)
// -------------------------------------------------------------------------------------
let
    Source        = Source_Workbook{[Item = "tblChannelSpend", Kind = "Table"]}[Data],
    ChangedTypes  = Table.TransformColumnTypes(Source, {
                        {"Month Start", type date}, {"Channel ID", type text},
                        {"Spend (INR)", Currency.Type}, {"Leads", Int64.Type}, {"Trials", Int64.Type}})
in
    ChangedTypes


// -------------------------------------------------------------------------------------
// 8. Targets  (lookup - no relationship; used through TREATAS in DAX)
// -------------------------------------------------------------------------------------
let
    Source        = Source_Workbook{[Item = "tblTargets", Kind = "Table"]}[Data],
    ChangedTypes  = Table.TransformColumnTypes(Source, {
                        {"Month Start", type date}, {"Channel ID", type text},
                        {"Target New Customers", Int64.Type}, {"Budget (INR)", Currency.Type}})
in
    ChangedTypes


// -------------------------------------------------------------------------------------
// 9. KPIThresholds  (lookup - no relationship; used through LOOKUPVALUE in DAX)
// -------------------------------------------------------------------------------------
let
    Source        = Source_Workbook{[Item = "tblKPIThresholds", Kind = "Table"]}[Data],
    ChangedTypes  = Table.TransformColumnTypes(Source, {
                        {"KPI", type text}, {"Direction", type text},
                        {"Good Threshold", type number}, {"Warning Threshold", type number},
                        {"Basis", type text}})
in
    ChangedTypes


// -------------------------------------------------------------------------------------
// 10. Customers  (fact)
//    Derived: Gross Profit to Date (merge Plans for the margin), Is Churned,
//             Activation Band, Tenure Band, Store Band, 6M Survival
// -------------------------------------------------------------------------------------
let
    Source        = Source_Workbook{[Item = "tblCustomers", Kind = "Table"]}[Data],
    ChangedTypes  = Table.TransformColumnTypes(Source, {
                        {"Customer ID", type text}, {"Signup Date", type date}, {"Channel ID", type text},
                        {"Plan ID", type text}, {"Segment ID", type text}, {"Geo ID", type text},
                        {"Coupon Code", type text}, {"Stores", Int64.Type}, {"Days to First Invoice", Int64.Type},
                        {"Monthly Fee (INR)", Currency.Type}, {"Months Active", Int64.Type}, {"Status", type text},
                        {"Churn Date", type date}, {"Discount (INR)", Currency.Type}, {"Revenue to Date (INR)", Currency.Type}}),
    Trimmed       = Table.TransformColumns(ChangedTypes, {
                        {"Customer ID", Text.Trim, type text}, {"Channel ID", Text.Trim, type text},
                        {"Plan ID", Text.Trim, type text}, {"Segment ID", Text.Trim, type text},
                        {"Geo ID", Text.Trim, type text}}),
    NoBlankRows   = Table.SelectRows(Trimmed, each [Customer ID] <> null and [Customer ID] <> ""),
    // gross profit needs the margin of the plan (blank Churn Date is kept: it means "still active")
    MergedPlan    = Table.NestedJoin(NoBlankRows, {"Plan ID"}, Plans, {"Plan ID"}, "PL", JoinKind.LeftOuter),
    ExpandedPlan  = Table.ExpandTableColumn(MergedPlan, "PL", {"Gross Margin %"}, {"PL Margin"}),
    AddGrossProfit = Table.AddColumn(ExpandedPlan, "Gross Profit to Date (INR)",
                        each [#"Revenue to Date (INR)"] * [PL Margin], Currency.Type),
    AddIsChurned  = Table.AddColumn(AddGrossProfit, "Is Churned", each if [Status] = "Churned" then 1 else 0, Int64.Type),
    AddActivation = Table.AddColumn(AddIsChurned, "Activation Band", each
                        let d = [Days to First Invoice] in
                        if d <= 1 then "1. 0-1 days"
                        else if d <= 3 then "2. 2-3 days"
                        else if d <= 7 then "3. 4-7 days"
                        else if d <= 14 then "4. 8-14 days"
                        else if d <= 30 then "5. 15-30 days"
                        else "6. 31-45 days", type text),
    AddTenure     = Table.AddColumn(AddActivation, "Tenure Band", each
                        let t = [Months Active] in
                        if t <= 3 then "1. 1-3 months"
                        else if t <= 6 then "2. 4-6 months"
                        else if t <= 12 then "3. 7-12 months"
                        else if t <= 24 then "4. 13-24 months"
                        else "5. 25-36 months", type text),
    AddStoreBand  = Table.AddColumn(AddTenure, "Store Band", each
                        if [Stores] = 1 then "1. 1 store"
                        else if [Stores] <= 3 then "2. 2-3 stores"
                        else if [Stores] <= 10 then "3. 4-10 stores"
                        else "4. 11+ stores", type text),
    // 6-month survival can only be judged for sign-ups up to 30-Jun-2025 (data ends 31-Dec-2025)
    AddSurvival   = Table.AddColumn(AddStoreBand, "6M Survival", each
                        if [Signup Date] > #date(2025, 6, 30) then "Not yet eligible"
                        else if [Months Active] >= 6 then "Survived"
                        else "Churned before 6 months", type text),
    RemovedHelpers = Table.RemoveColumns(AddSurvival, {"PL Margin"}),
    Sorted        = Table.Sort(RemovedHelpers, {{"Customer ID", Order.Ascending}})
in
    Sorted
