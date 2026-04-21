// =============================================================================
// Power Query M scripts for Tiller Financial Excel → Power BI
//
// How to use:
//   1. Open Power BI Desktop → Home → Transform Data (Power Query Editor)
//   2. For each query below, create a new Blank Query and paste the code.
//   3. Replace the FilePath parameter value with the actual path to your
//      tiller_data.xlsx file.
//   4. Close & Apply.
// =============================================================================


// ── Parameter ─────────────────────────────────────────────────────────────────
// Query name: FilePath
// Create this as a Text parameter in Power BI (Manage Parameters).
//
//   Default value: C:\Users\YourName\Documents\tiller_data.xlsx
//
// All other queries reference this parameter so you only update one place.


// ── 1. Transactions ───────────────────────────────────────────────────────────
// Query name: Transactions
let
    Source = Excel.Workbook(File.Contents(FilePath), null, true),
    Transactions_Sheet = Source{[Item="Transactions", Kind="Sheet"]}[Data],
    PromotedHeaders = Table.PromoteHeaders(Transactions_Sheet, [PromoteAllScalars=true]),
    ChangedTypes = Table.TransformColumnTypes(PromotedHeaders, {
        {"Date",        type date},
        {"Description", type text},
        {"Category",    type text},
        {"Amount",      type number},
        {"Account",     type text},
        {"Account #",   type text},
        {"Institution", type text},
        {"Month",       type text},
        {"Week",        type text},
        {"Full Description", type text},
        {"Date Added",  type date},
        {"Memo",        type text},
        {"Tags",        type text},
        {"ID",          type text}
    }),

    // Add helper columns
    AddedYear = Table.AddColumn(ChangedTypes, "Year", each Date.Year([Date]), Int64.Type),
    AddedMonthNum = Table.AddColumn(AddedYear, "Month Number", each Date.Month([Date]), Int64.Type),
    AddedMonthName = Table.AddColumn(AddedMonthNum, "Month Name",
        each Date.ToText([Date], "MMM"), type text),
    AddedYearMonth = Table.AddColumn(AddedMonthName, "Year-Month",
        each Date.ToText([Date], "yyyy-MM"), type text),
    AddedQuarter = Table.AddColumn(AddedYearMonth, "Quarter",
        each "Q" & Text.From(Date.QuarterOfYear([Date])), type text),
    AddedDayOfWeek = Table.AddColumn(AddedQuarter, "Day of Week",
        each Date.DayOfWeekName([Date]), type text),
    AddedIsExpense = Table.AddColumn(AddedDayOfWeek, "Is Expense",
        each [Amount] < 0, type logical),
    AddedAbsAmount = Table.AddColumn(AddedIsExpense, "Abs Amount",
        each Number.Abs([Amount]), type number),

    // Remove rows where Category is "Transfer" to avoid double-counting
    FilteredTransfers = Table.SelectRows(AddedAbsAmount,
        each [Category] <> "Transfer")
in
    FilteredTransfers


// ── 2. Balance History ────────────────────────────────────────────────────────
// Query name: BalanceHistory
let
    Source = Excel.Workbook(File.Contents(FilePath), null, true),
    BalanceHistory_Sheet = Source{[Item="Balance History", Kind="Sheet"]}[Data],
    PromotedHeaders = Table.PromoteHeaders(BalanceHistory_Sheet, [PromoteAllScalars=true]),
    ChangedTypes = Table.TransformColumnTypes(PromotedHeaders, {
        {"Date",        type date},
        {"Account",     type text},
        {"Account #",   type text},
        {"Institution", type text},
        {"Balance",     type number}
    }),
    AddedYear = Table.AddColumn(ChangedTypes, "Year", each Date.Year([Date]), Int64.Type),
    AddedYearMonth = Table.AddColumn(AddedYear, "Year-Month",
        each Date.ToText([Date], "yyyy-MM"), type text)
in
    AddedYearMonth


// ── 3. Categories ─────────────────────────────────────────────────────────────
// Query name: Categories
let
    Source = Excel.Workbook(File.Contents(FilePath), null, true),
    Categories_Sheet = Source{[Item="Categories", Kind="Sheet"]}[Data],
    PromotedHeaders = Table.PromoteHeaders(Categories_Sheet, [PromoteAllScalars=true]),
    ChangedTypes = Table.TransformColumnTypes(PromotedHeaders, {
        {"Category",          type text},
        {"Group",             type text},
        {"Type",              type text},
        {"Hide From Reports", type text},
        {"Rollover",          type text}
    }),

    // Unpivot the monthly budget columns into a single Budget column
    UnpivotedBudget = Table.UnpivotOtherColumns(ChangedTypes,
        {"Category", "Group", "Type", "Hide From Reports", "Rollover"},
        "Budget Month", "Monthly Budget"),

    AddedMonthNum = Table.AddColumn(UnpivotedBudget, "Month Number",
        each
            let
                months = {"Jan","Feb","Mar","Apr","May","Jun",
                           "Jul","Aug","Sep","Oct","Nov","Dec"},
                abbr   = Text.BeforeDelimiter([Budget Month], " Budget")
            in
                List.PositionOf(months, abbr) + 1,
        Int64.Type),

    ChangedBudgetType = Table.TransformColumnTypes(UnpivotedBudget,
        {{"Monthly Budget", type number}})
in
    ChangedBudgetType


// ── 4. Accounts ───────────────────────────────────────────────────────────────
// Query name: Accounts
let
    Source = Excel.Workbook(File.Contents(FilePath), null, true),
    Accounts_Sheet = Source{[Item="Accounts", Kind="Sheet"]}[Data],
    PromotedHeaders = Table.PromoteHeaders(Accounts_Sheet, [PromoteAllScalars=true]),
    ChangedTypes = Table.TransformColumnTypes(PromotedHeaders, {
        {"Account",                  type text},
        {"Account #",                type text},
        {"Institution",              type text},
        {"Type",                     type text},
        {"Exclude From Net Worth",   type text}
    })
in
    ChangedTypes


// ── 5. DateTable (standalone date dimension) ──────────────────────────────────
// Query name: DateTable
// Mark this table as a "Date Table" in Power BI (right-click → Mark as Date Table → Date)
let
    StartDate  = #date(2024, 1, 1),
    EndDate    = #date(2025, 12, 31),
    DayCount   = Duration.Days(EndDate - StartDate) + 1,
    DateList   = List.Dates(StartDate, DayCount, #duration(1, 0, 0, 0)),
    DateTable  = Table.FromList(DateList, Splitter.SplitByNothing(), {"Date"}),
    ChangedType = Table.TransformColumnTypes(DateTable, {{"Date", type date}}),
    AddedYear  = Table.AddColumn(ChangedType,  "Year",        each Date.Year([Date]),           Int64.Type),
    AddedQtr   = Table.AddColumn(AddedYear,    "Quarter",     each "Q" & Text.From(Date.QuarterOfYear([Date])), type text),
    AddedMonth = Table.AddColumn(AddedQtr,     "Month Number",each Date.Month([Date]),           Int64.Type),
    AddedMName = Table.AddColumn(AddedMonth,   "Month Name",  each Date.MonthName([Date]),       type text),
    AddedMAbbr = Table.AddColumn(AddedMName,   "Month Abbr",  each Date.ToText([Date], "MMM"),   type text),
    AddedWk    = Table.AddColumn(AddedMAbbr,   "Week Number", each Date.WeekOfYear([Date]),      Int64.Type),
    AddedDay   = Table.AddColumn(AddedWk,      "Day",         each Date.Day([Date]),             Int64.Type),
    AddedDOW   = Table.AddColumn(AddedDay,     "Day of Week", each Date.DayOfWeekName([Date]),   type text),
    AddedYM    = Table.AddColumn(AddedDOW,     "Year-Month",  each Date.ToText([Date], "yyyy-MM"),type text),
    AddedIsWE  = Table.AddColumn(AddedYM,      "Is Weekend",
        each Date.DayOfWeek([Date]) = 0 or Date.DayOfWeek([Date]) = 6, type logical)
in
    AddedIsWE
