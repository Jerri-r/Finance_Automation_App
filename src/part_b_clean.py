"""
Member B: clean the raw ERP exports, convert amounts to USD,
and sort the columns from A to Z.
"""

import os
from datetime import datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP

import pandas as pd

# Project root folder (one level above src/), so paths work from anywhere
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# ------------------------------------------------------------
# Step 1: Read the raw Excel file
# ------------------------------------------------------------
def read_raw_excel(raw_excel_path):
    # dtype=str reads every cell as text,
    # so supplier IDs like "000123" keep their leading zeros
    df = pd.read_excel(raw_excel_path, dtype=str)
    # Remove extra spaces around the column names
    df.columns = [str(c).strip() for c in df.columns]
    return df


# ------------------------------------------------------------
# Step 2: Translate the column names into standard English names
# ------------------------------------------------------------
# Left side = original column name, right side = standard name.
# To support a new column or a new system later, just edit this table.
# NOTE: keep the SYS_A keys in Chinese - they must match the headers in the A file.
COLUMN_MAP = {
    "SYS_A": {
        "传票日期": "posting_date",
        "传票号码": "document_no",
        "传票行号": "line_no",
        "发票号码": "invoice_no",
        "供应商编号": "supplier_id",
        "供应商名称": "supplier_name",
        "交易币别": "currency",
        "原币金额": "amount_original",
        "会计科目": "account_code",
        "部门代码": "department_code",
        "到期日": "due_date",
        "月末未付金额": "outstanding_original",
        "进项税额": "input_tax_original",
    },
    "SYS_B": {
        "Posting Date": "posting_date",
        "Document No.": "document_no",
        "Line Item No.": "line_no",
        "Invoice No.": "invoice_no",
        "Vendor ID": "supplier_id",
        "Vendor Name": "supplier_name",
        "Transaction Currency": "currency",
        "Amount in Transaction Currency": "amount_original",
        "G/L Account": "account_code",
        "Cost Center": "department_code",
        "Due Date": "due_date",
        "Outstanding Amount at Month-End": "outstanding_original",
        "Input VAT": "input_tax_original",
    },
}


def standardize_columns(df, system_type):
    mapping = COLUMN_MAP[system_type]
    # Check that every expected column exists in the file
    missing = [col for col in mapping if col not in df.columns]
    if missing:
        raise ValueError(f"{system_type} file is missing these columns: {', '.join(missing)}. "
                         "Please check the header row.")
    # Pick the columns by NAME (not by position), then rename them.
    # This is why a shuffled column order does not matter.
    return df[list(mapping)].rename(columns=mapping)

# ------------------------------------------------------------
# Step 3: Convert dates to YYYY-MM-DD and catch impossible dates
# ------------------------------------------------------------
# Each system writes dates differently:
#   SYS_A: 2026/11/05   SYS_B: 05.11.2026 (day.month.year)

DATE_FORMAT = {"SYS_A": "%Y/%m/%d", "SYS_B": "%d.%m.%Y"}

def parse_date(text, system_type, row_no):
    text = str(text).strip()
    # Try the system's own format first, then the format Excel uses
    # when a cell is stored as a real date (2026-11-05 00:00:00)
    for fmt in (DATE_FORMAT[system_type], "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
        try:
            # strptime also checks the calendar, so 2026/11/31 fails here
            return datetime.strptime(text, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue  # this format did not work, try the next one
    # None of the formats worked: stop and report the row number
    raise ValueError(f"Row {row_no}: invalid date {text}. Please correct it and try again.")

# ------------------------------------------------------------
# Step 4: Read amounts safely and round to 2 decimals
# ------------------------------------------------------------
def parse_amount(text, row_no, field_name):
    # Treat an empty cell as 0 (e.g. no outstanding amount)
    if text is None or pd.isna(text) or str(text).strip() == "":
        return Decimal("0")
    # Remove thousand separators: "1,000" -> "1000"
    text = str(text).strip().replace(",", "")
    try:
        # Decimal keeps exact values, unlike float (0.1 + 0.2 problem)
        return Decimal(text)
    except InvalidOperation:
        raise ValueError(f"Row {row_no}: {field_name} '{text}' is not a number. "
                         "Please correct it and try again.")


def round2(amount):
    # Round half up (accounting style): 0.125 -> 0.13
    # Python's built-in round() would give 0.12 (banker's rounding)
    return str(amount.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


# ------------------------------------------------------------
# Step 5: Load the daily FX table and look up a rate
# ------------------------------------------------------------
BASE_CURRENCY = "USD"  # every amount ends up in USD (System B's currency)


def load_fx_rates(fx_csv_path):
    # Read as text so the rate keeps all its digits (e.g. "1.0862")
    fx = pd.read_csv(fx_csv_path, dtype=str)
    rates = {}
    for _, r in fx.iterrows():
        # Only keep rates that convert INTO USD
        if r["to_currency"].strip().upper() != BASE_CURRENCY:
            continue
        # Key = (date, currency), value = rate
        # e.g. ("2026-11-05", "EUR") -> Decimal("1.0862")
        key = (r["date"].strip(), r["from_currency"].strip().upper())
        rates[key] = Decimal(r["exchange_rate"].strip())
    return rates


def get_rate(rates, date, currency, row_no):
    # Amounts already in USD do not need converting
    if currency == BASE_CURRENCY:
        return Decimal("1")
    rate = rates.get((date, currency))  # None if the key is not found
    if rate is None:
        # Never guess a rate: stop and tell the user what is missing
        raise ValueError(f"Row {row_no}: the FX table has no {currency} to {BASE_CURRENCY} rate "
                         f"for {date}. Please add it and try again.")
    return rate

# ------------------------------------------------------------
# Step 6: Clean every row and convert the amounts to USD
# ------------------------------------------------------------
# These fields must not be empty (invoice_no may be empty on purpose)
REQUIRED_FIELDS = ["posting_date", "supplier_id", "currency",
                   "amount_original", "account_code", "department_code"]


def to_text(value):
    # Turn empty cells (None / NaN) into "" and trim spaces
    if value is None or pd.isna(value):
        return ""
    return str(value).strip()


def clean_rows(df, system_type, rates):
    cleaned = []
    # enumerate(..., start=1) gives row numbers 1, 2, 3 ... for messages
    for row_no, (_, r) in enumerate(df.iterrows(), start=1):
        # 1) Required fields must be filled in
        for field in REQUIRED_FIELDS:
            if to_text(r[field]) == "":
                raise ValueError(f"Row {row_no}: required field {field} is empty. "
                                 "Please correct it and try again.")

        # 2) Dates -> YYYY-MM-DD (Step 3)
        posting_date = parse_date(r["posting_date"], system_type, row_no)
        due_date = ""
        if to_text(r["due_date"]) != "":
            due_date = parse_date(r["due_date"], system_type, row_no)

        # 3) Amounts -> Decimal (Step 4)
        currency = to_text(r["currency"]).upper()
        amount = parse_amount(r["amount_original"], row_no, "original amount")
        outstanding = parse_amount(r["outstanding_original"], row_no, "outstanding amount")
        input_tax = parse_amount(r["input_tax_original"], row_no, "input tax")

        # 4) Rate on the POSTING DATE (Step 5), used for all three amounts
        rate = get_rate(rates, posting_date, currency, row_no)

        # 5) Build the clean row with the 14 output columns
        cleaned.append({
            "account_code": to_text(r["account_code"]),
            "amount_original": round2(amount),
            "amount_usd": round2(amount * rate),
            "currency": currency,
            "department_code": to_text(r["department_code"]),
            "document_no": to_text(r["document_no"]),
            "due_date": due_date,
            "input_tax_usd": round2(input_tax * rate),
            "invoice_no": to_text(r["invoice_no"]),
            "line_no": to_text(r["line_no"]),
            "outstanding_amount_usd": round2(outstanding * rate),
            "posting_date": posting_date,
            "supplier_id": to_text(r["supplier_id"]),
            "supplier_name": to_text(r["supplier_name"]),
        })
    return cleaned


# ------------------------------------------------------------
# Step 7: Sort the columns A -> Z and save as CSV
# ------------------------------------------------------------
def save_sorted_csv(rows, output_csv_path):
    df = pd.DataFrame(rows)
    # sorted() puts the column names in alphabetical order (A -> Z)
    df = df[sorted(df.columns)]
    # Create the output folder (e.g. temp/) if it does not exist yet
    os.makedirs(os.path.dirname(output_csv_path) or ".", exist_ok=True)
    # index=False: do not write pandas' own row numbers (0, 1, 2 ...)
    # utf-8-sig: Chinese text displays correctly when opened in Excel
    df.to_csv(output_csv_path, index=False, encoding="utf-8-sig")
    return len(df)


# ------------------------------------------------------------
# Step 8: The official function that the main window will call
# ------------------------------------------------------------
def clean_and_sort_data(raw_excel_path: str, system_type: str,
                        daily_fx_csv_path: str, output_csv_path: str) -> dict:
    """Clean one raw ERP export, convert to USD, sort columns A-Z and save as CSV."""
    # The result dictionary. The key names must match the handbook exactly.
    # Keep the path exactly as the main window gave it, to return it unchanged
    output_path_given = output_csv_path
    try:
        # Turn relative paths like "temp/x.csv" into full paths from the project root
        raw_excel_path, daily_fx_csv_path, output_csv_path = [
            os.path.join(ROOT, p) for p in (raw_excel_path, daily_fx_csv_path, output_csv_path)]
        # Check the inputs before doing any work
        if system_type not in COLUMN_MAP:
            raise ValueError(f"Unknown system type {system_type}. Use SYS_A or SYS_B.")
        for path in (raw_excel_path, daily_fx_csv_path):
            if not os.path.exists(path):
                raise ValueError(f"File not found: {path}")

        # Steps 1 to 7, in order
        df = read_raw_excel(raw_excel_path)              # Step 1
        df = standardize_columns(df, system_type)        # Step 2
        df = df.dropna(how="all")                        # skip fully empty rows
        rates = load_fx_rates(daily_fx_csv_path)         # Step 5
        rows = clean_rows(df, system_type, rates)        # Steps 3, 4, 6
        row_count = save_sorted_csv(rows, output_csv_path)  # Step 7

        return {"isSuccess": True, "outputCsvPath": output_path_given,
                "rowCount": row_count, "errorMessage": ""}

    except Exception as e:
        # Any problem: do NOT crash the app, return a clear message instead
        return {"isSuccess": False, "outputCsvPath": "",
                "rowCount": 0, "errorMessage": str(e)}


if __name__ == "__main__":
    FX = "temp/daily_fx_rates.csv"

    # Acceptance test 1: the original A file has a fake date on row 6
    print("Test 1:", clean_and_sort_data("data/raw/A_2026-11.xlsx", "SYS_A",
                                         FX, "temp/standardized_A.csv"))

    # Make a copy of A without row 6 (Excel row 7, because row 1 is the header)
    import openpyxl
    # Use ROOT here too, so the test works from any working folder
    wb = openpyxl.load_workbook(os.path.join(ROOT, "data/raw/A_2026-11.xlsx"))
    wb.active.delete_rows(7)
    wb.save(os.path.join(ROOT, "data/raw/A_2026-11_fixed.xlsx"))

    # Acceptance test 2: normal output for A (fixed) and B
    print("Test 2A:", clean_and_sort_data("data/raw/A_2026-11_fixed.xlsx", "SYS_A",
                                          FX, "temp/standardized_A.csv"))
    print("Test 2B:", clean_and_sort_data("data/raw/B_2026-11.xlsx", "SYS_B",
                                          FX, "temp/standardized_B.csv"))