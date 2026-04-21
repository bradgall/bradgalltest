# Power BI Data Model — Relationships

## Tables

| Table          | Source Sheet       | Grain                          |
|----------------|--------------------|--------------------------------|
| Transactions   | Transactions       | One row per transaction        |
| BalanceHistory | Balance History    | One row per account per month  |
| Categories     | Categories         | One row per category per month |
| Accounts       | Accounts           | One row per account            |
| DateTable      | Generated in Power Query | One row per calendar day |

## Relationships

```
DateTable[Date]  ──(1:*)──  Transactions[Date]
DateTable[Date]  ──(1:*)──  BalanceHistory[Date]

Categories[Category]  ──(1:*)──  Transactions[Category]
Accounts[Account]     ──(1:*)──  Transactions[Account]
Accounts[Account]     ──(1:*)──  BalanceHistory[Account]
```

### Cardinality notes
- All relationships are **one-to-many** with **single** cross-filter direction,
  except DateTable → Transactions which uses **both** directions to allow
  time intelligence measures to filter slicers.
- Mark **DateTable[Date]** as the official Date Table in Power BI
  (right-click table → Mark as date table → select Date column).

## Recommended Page Layout

### Page 1 — Monthly Overview
- KPI cards: Total Income | Total Spending | Net Cash Flow | Savings Rate
- Bar chart: Spending by Category (current month)
- Line chart: Income vs. Spending trend (monthly, 12 months)
- Slicer: Year, Month

### Page 2 — Budget vs. Actual
- Table: Category | Group | Monthly Budget | Actual Spending | Variance | Variance %
- Bar chart: Budget Variance by Group (conditional formatting: red = over)
- Gauge: Overall budget utilisation %
- Slicer: Month, Group

### Page 3 — Net Worth & Balances
- KPI cards: Latest Net Worth | MoM Change | YTD Change
- Area chart: Net Worth over time
- Clustered bar: Account Balance by account (latest month)
- Line chart: Balance History per account
- Slicer: Year

### Page 4 — Transaction Detail
- Matrix: Year-Month × Category → Spending
- Table: Date | Description | Category | Amount | Account (with search)
- Bar chart: Top 10 spending categories (all time)
- Slicer: Account, Category, Date range
