"""
Generates a Tiller-compatible Excel spreadsheet with realistic sample financial data.
Run this script to produce tiller_data.xlsx, then connect Power BI to that file.

Usage:
    pip install openpyxl
    python generate_tiller_data.py
"""

import random
from datetime import date, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

SEED = 42
random.seed(SEED)

# --------------------------------------------------------------------------- #
# Sample data definitions
# --------------------------------------------------------------------------- #

ACCOUNTS = [
    ("Checking",      "1234", "Chase Bank",       "checking"),
    ("Savings",       "5678", "Chase Bank",       "savings"),
    ("Credit Card",   "9012", "Citi Bank",        "credit"),
    ("Investment",    "3456", "Fidelity",         "investment"),
]

CATEGORIES = [
    # name,                    group,            type
    ("Paycheck",               "Income",         "income"),
    ("Freelance",              "Income",         "income"),
    ("Interest Income",        "Income",         "income"),
    ("Rent",                   "Housing",        "expense"),
    ("Utilities",              "Housing",        "expense"),
    ("Internet",               "Housing",        "expense"),
    ("Groceries",              "Food & Dining",  "expense"),
    ("Restaurants",            "Food & Dining",  "expense"),
    ("Coffee Shops",           "Food & Dining",  "expense"),
    ("Gas",                    "Transportation", "expense"),
    ("Parking",                "Transportation", "expense"),
    ("Rideshare",              "Transportation", "expense"),
    ("Health Insurance",       "Health",         "expense"),
    ("Pharmacy",               "Health",         "expense"),
    ("Gym",                    "Health",         "expense"),
    ("Streaming",              "Entertainment",  "expense"),
    ("Movies",                 "Entertainment",  "expense"),
    ("Books",                  "Entertainment",  "expense"),
    ("Clothing",               "Shopping",       "expense"),
    ("Electronics",            "Shopping",       "expense"),
    ("Online Shopping",        "Shopping",       "expense"),
    ("Cell Phone",             "Subscriptions",  "expense"),
    ("Software",               "Subscriptions",  "expense"),
    ("Transfer",               "Transfer",       "transfer"),
    ("Uncategorized",          "Other",          "expense"),
]

MONTHLY_BUDGETS = {
    "Rent": 1800, "Utilities": 150, "Internet": 60,
    "Groceries": 500, "Restaurants": 200, "Coffee Shops": 60,
    "Gas": 120, "Parking": 40, "Rideshare": 80,
    "Health Insurance": 300, "Pharmacy": 50, "Gym": 45,
    "Streaming": 35, "Movies": 30, "Books": 20,
    "Clothing": 100, "Electronics": 50, "Online Shopping": 150,
    "Cell Phone": 80, "Software": 30,
}

TRANSACTION_TEMPLATES = [
    ("Paycheck",         "ACH Deposit - EMPLOYER DIRECT DEP", "Checking", 4200,  4200,  False),
    ("Freelance",        "Venmo Payment",                      "Checking", 300,   1200,  False),
    ("Interest Income",  "Interest Earned",                    "Savings",  5,     25,    False),
    ("Rent",             "ACH - Property Management LLC",      "Checking", -1800, -1800, True),
    ("Utilities",        "Electric Company",                   "Checking", -90,   -160,  False),
    ("Internet",         "ISP Monthly Bill",                   "Credit Card", -60, -60,  True),
    ("Groceries",        "WHOLE FOODS MARKET",                 "Credit Card", -40, -180, False),
    ("Groceries",        "TRADER JOE'S",                       "Credit Card", -30, -120, False),
    ("Restaurants",      "CHIPOTLE",                           "Credit Card", -10, -20,  False),
    ("Restaurants",      "LOCAL BISTRO",                       "Credit Card", -25, -75,  False),
    ("Coffee Shops",     "STARBUCKS",                          "Credit Card", -5,  -12,  False),
    ("Gas",              "SHELL",                              "Checking",  -35,  -65,   False),
    ("Parking",          "PARKWAY PARKING",                    "Credit Card", -10, -25,  False),
    ("Rideshare",        "UBER",                               "Credit Card", -15, -45,  False),
    ("Health Insurance", "BCBS PREMIUM",                       "Checking",  -300, -300,  True),
    ("Pharmacy",         "CVS PHARMACY",                       "Credit Card", -15, -55,  False),
    ("Gym",              "FITNESS CLUB MONTHLY",               "Credit Card", -45, -45,  True),
    ("Streaming",        "NETFLIX",                            "Credit Card", -15, -15,  True),
    ("Streaming",        "SPOTIFY",                            "Credit Card", -10, -10,  True),
    ("Movies",           "AMC THEATRES",                       "Credit Card", -15, -30,  False),
    ("Books",            "AMAZON BOOKS",                       "Credit Card", -12, -25,  False),
    ("Clothing",         "TARGET",                             "Credit Card", -30, -120, False),
    ("Electronics",      "BEST BUY",                          "Credit Card", -25, -200, False),
    ("Online Shopping",  "AMAZON.COM",                         "Credit Card", -20, -150, False),
    ("Cell Phone",       "VERIZON WIRELESS",                   "Credit Card", -80, -80,  True),
    ("Software",         "ADOBE CREATIVE CLOUD",               "Credit Card", -30, -30,  True),
    ("Transfer",         "Transfer to Savings",                "Checking",   -500, -500, False),
    ("Transfer",         "Transfer from Checking",             "Savings",    500,  500,  False),
]


def random_date_in_month(year: int, month: int) -> date:
    first = date(year, month, 1)
    last_day = (date(year, month % 12 + 1, 1) - timedelta(days=1)).day if month < 12 else 31
    return first + timedelta(days=random.randint(0, last_day - 1))


def generate_transactions(start: date, months: int) -> list[dict]:
    rows = []
    tx_id = 1

    for m in range(months):
        yr = (start.replace(day=1) + timedelta(days=32 * m)).year
        mo = (start.replace(day=1) + timedelta(days=32 * m)).month

        for tmpl in TRANSACTION_TEMPLATES:
            cat, desc, acct_name, lo, hi, is_fixed = tmpl

            # Find account details
            acct = next((a for a in ACCOUNTS if a[0] == acct_name), ACCOUNTS[0])
            acct_name_full, acct_num, institution, _ = acct

            # Determine occurrence count for variable transactions
            count = 1 if is_fixed else random.randint(1, 3)

            for _ in range(count):
                amount = lo if is_fixed else round(random.uniform(lo, hi), 2)
                tx_date = random_date_in_month(yr, mo)
                # Paycheck lands on the 1st and 15th
                if cat == "Paycheck":
                    tx_date = date(yr, mo, random.choice([1, 15]))

                rows.append({
                    "Date":             tx_date,
                    "Description":      desc,
                    "Category":         cat,
                    "Amount":           amount,
                    "Account":          acct_name_full,
                    "Account #":        acct_num,
                    "Institution":      institution,
                    "Month":            tx_date.strftime("%Y-%m"),
                    "Week":             tx_date.strftime("%Y-W%V"),
                    "Check Number":     "",
                    "Full Description": desc,
                    "Date Added":       date.today().isoformat(),
                    "Memo":             "",
                    "Tags":             "",
                    "ID":               f"tiller-{tx_id:05d}",
                })
                tx_id += 1

    rows.sort(key=lambda r: r["Date"], reverse=True)
    return rows


def generate_balance_history(transactions: list[dict], months: int, start: date) -> list[dict]:
    rows = []
    starting_balances = {
        "Checking":    5000.0,
        "Savings":     12000.0,
        "Credit Card": 0.0,
        "Investment":  35000.0,
    }

    for m in range(months):
        mo_date = (start.replace(day=1) + timedelta(days=32 * m))
        snap_date = date(mo_date.year, mo_date.month, 1)

        for acct_name, acct_num, institution, _ in ACCOUNTS:
            # Sum transactions for this account through this month
            balance = starting_balances[acct_name]
            for tx in transactions:
                if tx["Account"] == acct_name and tx["Date"] <= snap_date:
                    balance += tx["Amount"]
            # Investment grows ~0.8% per month
            if acct_name == "Investment":
                balance = starting_balances["Investment"] * (1.008 ** m) + random.uniform(-500, 500)

            rows.append({
                "Date":        snap_date,
                "Account":     acct_name,
                "Account #":   acct_num,
                "Institution": institution,
                "Balance":     round(balance, 2),
            })

    return rows


# --------------------------------------------------------------------------- #
# Style helpers
# --------------------------------------------------------------------------- #

HEADER_FILL   = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT   = Font(color="FFFFFF", bold=True)
ALT_ROW_FILL  = PatternFill("solid", fgColor="DEEAF1")
BORDER_SIDE   = Side(style="thin", color="BDD7EE")


def header_style(cell):
    cell.fill = HEADER_FILL
    cell.font = HEADER_FONT
    cell.alignment = Alignment(horizontal="center", vertical="center")


def apply_table_styles(ws, n_rows: int, n_cols: int, start_row: int = 1):
    border = Border(
        left=Side(style="thin", color="BDD7EE"),
        right=Side(style="thin", color="BDD7EE"),
        top=Side(style="thin", color="BDD7EE"),
        bottom=Side(style="thin", color="BDD7EE"),
    )
    for row in ws.iter_rows(min_row=start_row + 1, max_row=start_row + n_rows,
                            min_col=1, max_col=n_cols):
        for i, cell in enumerate(row):
            cell.border = border
            if (cell.row - start_row) % 2 == 0:
                cell.fill = ALT_ROW_FILL


def auto_width(ws):
    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=10)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 40)


# --------------------------------------------------------------------------- #
# Sheet builders
# --------------------------------------------------------------------------- #

def build_transactions_sheet(wb: Workbook, transactions: list[dict]):
    ws = wb.create_sheet("Transactions")
    headers = [
        "Date", "Description", "Category", "Amount",
        "Account", "Account #", "Institution",
        "Month", "Week", "Check Number", "Full Description",
        "Date Added", "Memo", "Tags", "ID",
    ]
    ws.append(headers)
    ws.row_dimensions[1].height = 20
    for cell in ws[1]:
        header_style(cell)

    for tx in transactions:
        ws.append([tx[h] for h in headers])

    # Format Amount column (D)
    for row in ws.iter_rows(min_row=2, min_col=4, max_col=4):
        for cell in row:
            cell.number_format = "#,##0.00"

    # Format Date columns
    for col in [1, 12]:
        for row in ws.iter_rows(min_row=2, min_col=col, max_col=col):
            for cell in row:
                cell.number_format = "YYYY-MM-DD"

    apply_table_styles(ws, len(transactions), len(headers))
    auto_width(ws)
    ws.freeze_panes = "A2"


def build_balance_history_sheet(wb: Workbook, balances: list[dict]):
    ws = wb.create_sheet("Balance History")
    headers = ["Date", "Account", "Account #", "Institution", "Balance"]
    ws.append(headers)
    ws.row_dimensions[1].height = 20
    for cell in ws[1]:
        header_style(cell)

    for b in balances:
        ws.append([b[h] for h in headers])

    for row in ws.iter_rows(min_row=2, min_col=5, max_col=5):
        for cell in row:
            cell.number_format = "#,##0.00"
    for row in ws.iter_rows(min_row=2, min_col=1, max_col=1):
        for cell in row:
            cell.number_format = "YYYY-MM-DD"

    apply_table_styles(ws, len(balances), len(headers))
    auto_width(ws)
    ws.freeze_panes = "A2"


def build_categories_sheet(wb: Workbook):
    ws = wb.create_sheet("Categories")
    headers = [
        "Category", "Group", "Type", "Hide From Reports",
        "Rollover", "Jan Budget", "Feb Budget", "Mar Budget",
        "Apr Budget", "May Budget", "Jun Budget",
        "Jul Budget", "Aug Budget", "Sep Budget",
        "Oct Budget", "Nov Budget", "Dec Budget",
    ]
    ws.append(headers)
    ws.row_dimensions[1].height = 20
    for cell in ws[1]:
        header_style(cell)

    for cat_name, group, cat_type in CATEGORIES:
        budget = MONTHLY_BUDGETS.get(cat_name, 0)
        row = [cat_name, group, cat_type, "No", "No"] + [budget] * 12
        ws.append(row)

    for row in ws.iter_rows(min_row=2, min_col=6, max_col=17):
        for cell in row:
            cell.number_format = "#,##0"

    apply_table_styles(ws, len(CATEGORIES), len(headers))
    auto_width(ws)
    ws.freeze_panes = "A2"


def build_accounts_sheet(wb: Workbook):
    ws = wb.create_sheet("Accounts")
    headers = ["Account", "Account #", "Institution", "Type", "Exclude From Net Worth"]
    ws.append(headers)
    ws.row_dimensions[1].height = 20
    for cell in ws[1]:
        header_style(cell)

    for acct_name, acct_num, institution, acct_type in ACCOUNTS:
        ws.append([acct_name, acct_num, institution, acct_type, "No"])

    apply_table_styles(ws, len(ACCOUNTS), len(headers))
    auto_width(ws)


# --------------------------------------------------------------------------- #
# Main
# --------------------------------------------------------------------------- #

def main():
    output_path = "data/tiller_data.xlsx"
    start_date  = date(2024, 1, 1)
    months      = 15  # 15 months of data

    print("Generating transactions...")
    transactions = generate_transactions(start_date, months)
    print(f"  {len(transactions)} transactions generated")

    print("Generating balance history...")
    balances = generate_balance_history(transactions, months, start_date)
    print(f"  {len(balances)} balance snapshots generated")

    print("Building workbook...")
    wb = Workbook()
    wb.remove(wb.active)  # remove default sheet

    build_transactions_sheet(wb, transactions)
    build_balance_history_sheet(wb, balances)
    build_categories_sheet(wb)
    build_accounts_sheet(wb)

    wb.save(output_path)
    print(f"\nSaved: {output_path}")
    print("Next: open Power BI Desktop and connect to this file using the")
    print("      Power Query M scripts in powerbi/queries.m")


if __name__ == "__main__":
    main()
