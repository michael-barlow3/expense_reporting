import datetime
import re
from collections import defaultdict
from copy import copy
import openpyxl
from openpyxl.styles import PatternFill

# ==============================================================================
# CONFIGURATION
# ==============================================================================
CHECKING_FILE = "2026-Checking.xlsx"
TEMPLATE_FILE = "Budget_Planner.xlsx"
OUTPUT_FILE = "Budget_Planner_Filled.xlsx"

# Highlight fill for user-input cells on Debt Payoff Tracker (Cols C, D, E)
HIGHLIGHT_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")


def copy_cell_style(src, dst):
    """Copy font, fill, border, alignment, and number_format from src to dst."""
    if src.has_style:
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
        dst.alignment = copy(src.alignment)
        dst.number_format = src.number_format


def parse_date(val):
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    return datetime.datetime.strptime(str(val)[:10], "%Y-%m-%d").date()


def main():
    # 1. Load Checking Transactions (handle multi-sheet or raw transaction tab)
    wb_chk = openpyxl.load_workbook(CHECKING_FILE, data_only=True)
    tx_sheet = None
    for name in wb_chk.sheetnames:
        ws = wb_chk[name]
        headers = [str(ws.cell(1, c).value).strip() for c in range(1, ws.max_column + 1)]
        if "Transaction Description" in headers and "Category" in headers:
            tx_sheet = ws
            break
    if tx_sheet is None:
        tx_sheet = wb_chk[wb_chk.sheetnames[-1]]

    headers = {str(tx_sheet.cell(1, c).value).strip(): c for c in range(1, tx_sheet.max_column + 1)}
    raw_transactions = []
    for r in range(2, tx_sheet.max_row + 1):
        desc = tx_sheet.cell(r, headers["Transaction Description"]).value
        dt_val = tx_sheet.cell(r, headers["Date"]).value
        if not desc or not dt_val:
            continue
        tx_type = str(tx_sheet.cell(r, headers["Type"]).value or "").strip()
        amt_raw = tx_sheet.cell(r, headers.get("Transaction Amount", headers["Amount"])).value
        amount = abs(float(amt_raw))
        merchant = str(tx_sheet.cell(r, headers["Merchant"]).value or "").strip()
        orig_cat = str(tx_sheet.cell(r, headers["Category"]).value or "Uncategorized").strip()
        dt = parse_date(dt_val)
        raw_transactions.append({
            "date": dt,
            "description": str(desc).strip(),
            "type": tx_type,
            "amount": amount,
            "merchant": merchant,
            "orig_cat": orig_cat,
        })

    # Sort chronologically ascending
    raw_transactions.sort(key=lambda x: x["date"])

    # Load Budget Planner Template (keep formulas intact)
    wb = openpyxl.load_workbook(TEMPLATE_FILE)
    ws_setup = wb["1. Setup"]
    ws_bills = wb["2. Recurring Bills"]
    ws_log = wb["3. Transaction Log"]
    ws_dash = wb["4. Biweekly Dashboard"]
    ws_debt = wb["5. Debt Payoff Tracker"]
    ws_annual = wb["6. Annual Overview"]

    # ==========================================================================
    # STEP 1: CLEAN SAMPLE DATA FIRST
    # ==========================================================================
    # Clear 3. Transaction Log (rows 5-104, keeping Col E formulas intact)
    for r in range(5, 105):
        for c in [1, 2, 3, 4, 6, 7]:
            ws_log.cell(r, c).value = None

    # Clear 2. Recurring Bills (rows 8-27)
    for r in range(8, 28):
        for c in range(1, 9):
            ws_bills.cell(r, c).value = None

    # Clear 5. Debt Payoff Tracker (rows 11-18, columns A-F only; preserve G-J formulas)
    for r in range(11, 19):
        for c in range(1, 7):
            ws_debt.cell(r, c).value = None

    # ==========================================================================
    # STEP 2: UPDATE `1. Setup` (Rows 6-23) IN PLACE
    # ==========================================================================
    master_rows = [
        (6,  "Paycheck 1 (Biweekly)",    "Income",  "Income"),
        (7,  "Paycheck 2 (Biweekly)",    "Income",  "Income"),
        (8,  "Side Hustle / Extra",      "Income",  "Income"),
        (9,  "Rent / Mortgage",          "Expense", "Needs (50%)"),
        (10, "Electric, Gas & Water",    "Expense", "Needs (50%)"),
        (11, "Internet & Phone",         "Expense", "Needs (50%)"),
        (12, "Groceries",                "Expense", "Needs (50%)"),
        (13, "Gas & Transit",            "Expense", "Needs (50%)"),
        (14, "Insurance & Medical",      "Expense", "Needs (50%)"),
        (15, "Alimony & Fixed Bills",    "Expense", "Needs (50%)"),
        (16, "Minimum Debt Payments",    "Expense", "Needs (50%)"),
        (17, "Dining Out & Coffee",      "Expense", "Wants (30%)"),
        (18, "Subscriptions & Streaming","Expense", "Wants (30%)"),
        (19, "Shopping & Personal Care", "Expense", "Wants (30%)"),
        (20, "Entertainment & Fun",      "Expense", "Wants (30%)"),
        (21, "Emergency Fund",           "Expense", "Savings/Debt (20%)"),
        (22, "Sinking Funds Transfer",   "Expense", "Savings/Debt (20%)"),
        (23, "Extra Debt Payoff",        "Expense", "Savings/Debt (20%)"),
    ]

    for r, cat_name, cat_type, bucket in master_rows:
        ws_setup.cell(r, 1).value = cat_name
        ws_setup.cell(r, 2).value = cat_type
        ws_setup.cell(r, 3).value = bucket

    # Sync category labels on 4. Biweekly Dashboard (rows 18-35) & 6. Annual Overview (rows 5-22)
    for idx, (_, cat_name, _, bucket) in enumerate(master_rows):
        ws_dash.cell(18 + idx, 1).value = cat_name
        ws_dash.cell(18 + idx, 2).value = bucket
        ws_annual.cell(5 + idx, 1).value = cat_name

    # ==========================================================================
    # CATEGORY MAPPING FUNCTION
    # ==========================================================================
    def map_to_planner_category(tx):
        orig = tx["orig_cat"]
        merch = tx["merchant"].lower()
        desc = tx["description"].lower()
        tx_type = tx["type"]
        day = tx["date"].day

        # 1. Income / Payroll / Extra Deposits
        if tx_type == "Income" or orig == "Income / Deposits":
            if "dbitpro" in desc or "payroll" in merch:
                return "Paycheck 1 (Biweekly)" if day <= 14 else "Paycheck 2 (Biweekly)"
            if "360 checking" in desc and "adjustment" not in desc:
                return None
            return "Side Hustle / Extra"

        # 2. Internal Checking Transfers (exclude to avoid double counting)
        if "360 checking" in desc:
            return None

        # 3. Debt & Loan Payments
        if orig == "Credit Card Payment" or any(k in merch for k in ["chase credit", "capital one", "comenity"]):
            return "Minimum Debt Payments"
        if any(k in merch for k in ["lendingclub", "happenbank"]):
            return "Minimum Debt Payments"

        # 4. Standard Category Mapping
        mapping = {
            "Rent": "Rent / Mortgage",
            "Utilities": "Electric, Gas & Water",
            "Internet Connectivity": "Internet & Phone",
            "Groceries": "Groceries",
            "Bakery": "Groceries",
            "Gas & Convenience": "Gas & Transit",
            "Auto & DMV": "Gas & Transit",
            "Tolls": "Gas & Transit",
            "Parking": "Gas & Transit",
            "Insurance": "Insurance & Medical",
            "Pharmacy & Health": "Insurance & Medical",
            "Dr. Visit": "Insurance & Medical",
            "Alimony": "Alimony & Fixed Bills",
            "Bills & Services": "Alimony & Fixed Bills",
            "Dining": "Dining Out & Coffee",
            "Dining & Beverages": "Dining Out & Coffee",
            "Subscriptions": "Subscriptions & Streaming",
            "Software & Apps": "Subscriptions & Streaming",
            "Shopping": "Shopping & Personal Care",
            "Personal Care": "Shopping & Personal Care",
            "Pets": "Shopping & Personal Care",
            "Donations & Political": "Shopping & Personal Care",
            "Uncategorized": "Shopping & Personal Care",
            "Entertainment": "Entertainment & Fun",
            "Travel & Transit": "Entertainment & Fun",
        }
        if orig in mapping:
            if "t-mobile" in merch:
                return "Internet & Phone"
            return mapping[orig]

        # 5. Transfers & Payments / Banking & Transfers
        if orig in ("Banking & Transfers", "Transfers & Payments"):
            if "members 1st" in desc or "td bank" in merch:
                return "Sinking Funds Transfer"
            return "Shopping & Personal Care"

        return "Shopping & Personal Care"

    # Filter & map transactions
    mapped_txs = []
    category_totals = defaultdict(float)
    for tx in raw_transactions:
        mapped_cat = map_to_planner_category(tx)
        if mapped_cat is None:
            continue
        tx["mapped_cat"] = mapped_cat
        mapped_txs.append(tx)
        category_totals[mapped_cat] += tx["amount"]

    # Populate Column D (Biweekly Target) on `1. Setup`
    months_present = len({(t["date"].year, t["date"].month) for t in mapped_txs}) or 12
    for r, cat_name, _, _ in master_rows:
        if cat_name in ("Paycheck 1 (Biweekly)", "Paycheck 2 (Biweekly)"):
            ws_setup.cell(r, 4).value = 4403.46
        elif cat_name == "Side Hustle / Extra":
            ws_setup.cell(r, 4).value = round(category_totals[cat_name] / 26.0, 2)
        else:
            monthly_avg = category_totals[cat_name] / months_present
            ws_setup.cell(r, 4).value = round(monthly_avg / 2.0, 2)

    # ==========================================================================
    # STEP 3: POPULATE `2. Recurring Bills` (Rows 8-27)
    # ==========================================================================
    recurring_specs = [
        ("High Company (Rent)",       "Rent / Mortgage",          6,  2318.25, "Yes", ["highcompany", "high company"]),
        ("ExpertPay (Alimony)",       "Alimony & Fixed Bills",    15, 1350.00, "Yes", ["expertpay"]),
        ("Geisinger Health Plan",     "Insurance & Medical",      1,  1067.60, "Yes", ["geisinger"]),
        ("PPL Electric Utilities",    "Electric, Gas & Water",    1,   303.39, "Yes", ["ppl eu", "ppl electric"]),
        ("UGI Utilities",             "Electric, Gas & Water",    22,   25.26, "Yes", ["ugi"]),
        ("T-Mobile Wireless",         "Internet & Phone",         20,  312.68, "Yes", ["t-mobile", "tmobile"]),
        ("GEICO Auto Insurance",      "Insurance & Medical",      27,  182.07, "Yes", ["geico"]),
        ("Mutual of Omaha",           "Insurance & Medical",      29,  142.86, "Yes", ["mutual of omaha"]),
        ("DeltaCare Dental",          "Insurance & Medical",      26,   15.36, "Yes", ["deltacare"]),
        ("City Self Storage",         "Alimony & Fixed Bills",    7,   251.22, "Yes", ["city self storag"]),
        ("Chase Credit Card",         "Minimum Debt Payments",    7,   552.00, "Yes", ["chase credit"]),
        ("Capital One",               "Minimum Debt Payments",    15,  400.00, "Yes", ["capital one"]),
        ("HappenBank / LendingClub",  "Minimum Debt Payments",    3,   383.80, "Yes", ["happenbank", "lendingclub"]),
        ("Netflix",                   "Subscriptions & Streaming",12,   21.19, "Yes", ["netflix"]),
        ("Google / YouTube",          "Subscriptions & Streaming",29,   28.61, "Yes", ["youtube"]),
    ]

    dec_txs = [t for t in raw_transactions if t["date"].year == 2026 and t["date"].month == 12]

    for idx, (b_name, b_cat, due_day, amt, autopay, keywords) in enumerate(recurring_specs):
        r = 8 + idx
        cycle = "Paycheck 1" if due_day <= 14 else "Paycheck 2"
        is_paid = any(
            any(kw in t["description"].lower() or kw in t["merchant"].lower() for kw in keywords)
            for t in dec_txs
        )
        ws_bills.cell(r, 1).value = b_name
        ws_bills.cell(r, 2).value = b_cat
        ws_bills.cell(r, 3).value = due_day
        ws_bills.cell(r, 4).value = cycle
        ws_bills.cell(r, 5).value = amt
        ws_bills.cell(r, 6).value = autopay
        ws_bills.cell(r, 7).value = "Paid" if is_paid else "Unpaid"
        ws_bills.cell(r, 8).value = "Auto-imported from 2026-Checking"

    # ==========================================================================
    # STEP 4: POPULATE `3. Transaction Log` & EXPAND RANGES IF >100 ROWS
    # ==========================================================================
    start_row = 5
    last_row = start_row + len(mapped_txs) - 1
    template_row = 5

    for i, tx in enumerate(mapped_txs):
        r = start_row + i
        if r > 104:
            for c in range(1, 8):
                copy_cell_style(ws_log.cell(template_row, c), ws_log.cell(r, c))

        ws_log.cell(r, 1).value = tx["date"]
        ws_log.cell(r, 1).number_format = "YYYY-MM-DD"
        ws_log.cell(r, 2).value = "Paycheck 1" if tx["date"].day <= 14 else "Paycheck 2"
        merch_label = tx["merchant"] if tx["merchant"] else tx["description"][:40]
        ws_log.cell(r, 3).value = merch_label
        ws_log.cell(r, 4).value = tx["mapped_cat"]
        ws_log.cell(r, 5).value = (
            f'=IF(D{r}="","",IFERROR(INDEX(\'1. Setup\'!$B$6:$B$23,'
            f'MATCH(D{r},\'1. Setup\'!$A$6:$A$23,0)),"Expense"))'
        )
        ws_log.cell(r, 6).value = round(tx["amount"], 2)
        ws_log.cell(r, 7).value = tx["orig_cat"]

    # Extend Data Validations on `3. Transaction Log` to cover last_row
    if last_row > 104:
        for dv in ws_log.data_validations.dataValidation:
            sqref_str = str(dv.sqref)
            new_sqref = re.sub(r'(\$?[A-Z]+\$?)104\b', rf'\g<1>{last_row}', sqref_str)
            dv.sqref = new_sqref

        # Extend all SUMIFS / range references from row 104 to last_row across sheets
        for sheet in [ws_dash, ws_annual, ws_bills]:
            for row_cells in sheet.iter_rows():
                for cell in row_cells:
                    if isinstance(cell.value, str) and cell.value.startswith("="):
                        cell.value = re.sub(
                            r"('3\. Transaction Log'!\$[A-Z]+\$)104\b",
                            rf"\g<1>{last_row}",
                            cell.value,
                        )

    # ==========================================================================
    # STEP 5: PRE-FILL `5. Debt Payoff Tracker` (Rows 11-15)
    # ==========================================================================
    debt_accounts = [
        ("Chase Credit Card",    "Credit Card",        552.00),
        ("Capital One",          "Credit Card / Auto", 400.00),
        ("Comenity Credit Card", "Credit Card",        137.08),
        ("LendingClub",          "Personal Loan",      383.80),
        ("HappenBank",           "Personal Loan",      383.80),
    ]

    for idx, (acct_name, lender_type, min_pmt) in enumerate(debt_accounts):
        r = 11 + idx
        ws_debt.cell(r, 1).value = acct_name
        ws_debt.cell(r, 2).value = lender_type
        for col_idx in (3, 4, 5):
            ws_debt.cell(r, col_idx).value = None
            ws_debt.cell(r, col_idx).fill = HIGHLIGHT_FILL
        ws_debt.cell(r, 6).value = min_pmt

    # Save completed workbook
    wb.save(OUTPUT_FILE)
    print(f"Successfully transferred {len(mapped_txs)} transactions to '{OUTPUT_FILE}' (rows 5–{last_row}).")


if __name__ == "__main__":
    main()
