# Power BI + Tiller Financial Report

A Power BI report template connected to a Tiller-compatible Excel spreadsheet,
with 15 months of realistic sample financial data (Jan 2024 – Mar 2025).

## Repository structure

```
├── generate_tiller_data.py   # Generates data/tiller_data.xlsx with sample data
├── data/
│   └── tiller_data.xlsx      # Tiller-format Excel file (4 sheets, 743 transactions)
└── powerbi/
    ├── queries.m             # Power Query M scripts for each table
    ├── measures.dax          # DAX measures (income, spending, net worth, budgets)
    └── relationships.md      # Data model diagram + recommended report page layout
```

## Quick start

### 1. Generate / refresh the Excel data

```bash
pip install openpyxl
python generate_tiller_data.py
```

This writes `data/tiller_data.xlsx` with four sheets matching the Tiller format:

| Sheet           | Contents                                      |
|-----------------|-----------------------------------------------|
| Transactions    | 743 rows — date, description, category, amount, account |
| Balance History | Monthly account snapshots for 4 accounts      |
| Categories      | 25 categories with monthly budgets            |
| Accounts        | 4 accounts (checking, savings, credit, investment) |

### 2. Connect Power BI Desktop to the Excel file

1. Open **Power BI Desktop** → **Home → Get Data → Excel Workbook**
2. Browse to `data/tiller_data.xlsx` and select all four sheets
3. Open **Transform Data** (Power Query Editor)
4. For each query in `powerbi/queries.m`, replace the auto-generated steps
   with the corresponding M code (or create a **Text/CSV** parameter named
   `FilePath` pointing to the xlsx absolute path)
5. **Close & Apply**

### 3. Set up the data model

Follow `powerbi/relationships.md` to:
- Create the relationships between tables
- Mark `DateTable[Date]` as the official date table
- Add all measures from `powerbi/measures.dax`

### 4. Build the report pages

Four recommended pages are described in `powerbi/relationships.md`:

| Page | Focus |
|------|-------|
| Monthly Overview | Income vs. spending, savings rate |
| Budget vs. Actual | Category-level variance |
| Net Worth & Balances | Account balances over time |
| Transaction Detail | Searchable transaction drill-through |

## Using with real Tiller data

1. Connect your bank accounts at [tillerhq.com](https://www.tillerhq.com)
2. Enable the **Microsoft Excel Add-in** from the Tiller Money Feeds sidebar
3. Open the Tiller workbook in Excel and run a **Fill** to populate your data
4. In Power BI, update the `FilePath` parameter to point to your Tiller workbook
5. Click **Refresh** — all visuals update automatically

## Key DAX measures

| Measure | Description |
|---------|-------------|
| `Total Income` | Sum of positive transaction amounts |
| `Total Spending` | Sum of absolute negative transaction amounts |
| `Net Cash Flow` | Income minus spending |
| `Savings Rate %` | Net cash flow ÷ income |
| `Budget Variance` | Budget minus actual spending |
| `Latest Net Worth` | Most recent sum of all account balances |
| `Net Worth MoM Change` | Month-over-month net worth delta |
| `Spending YoY Change %` | Year-over-year spending percentage change |
