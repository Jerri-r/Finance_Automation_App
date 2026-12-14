"""Header validation and daily exchange rates for the desktop app."""

import csv
import json
import os
import re
from collections import Counter
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation
from pathlib import Path
from tempfile import NamedTemporaryFile
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import Request, urlopen
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException


CONFIG_PATH = Path(__file__).resolve().parent.parent / "config" / "allowed_columns.xlsx"
FX_API = "https://api.frankfurter.dev/v2/providers/ecb/rates"
FX_FIELDS = ("date", "from_currency", "to_currency", "exchange_rate", "rate_source")
ONE_DAY = timedelta(days=1)


def _header_rules(system_type):
    if system_type not in ("SYS_A", "SYS_B"):
        raise ValueError(f"Unknown system type {system_type}. Use SYS_A or SYS_B.")

    workbook = load_workbook(CONFIG_PATH, read_only=True, data_only=True)
    try:
        rows = workbook[system_type].iter_rows(min_row=2, values_only=True)
        return {
            str(raw_header).strip(): (standard_name, bool(required))
            for raw_header, standard_name, required in rows
            if raw_header
        }
    finally:
        workbook.close()


def _validated_headers(sheet, rules):
    first_row = next(sheet.iter_rows(max_row=1, values_only=True), ())
    headers = [str(value).strip() if value is not None else "" for value in first_row]
    while headers and not headers[-1]:
        headers.pop()
    if not headers or "" in headers:
        raise ValueError("The header row is empty or contains a blank column name.")

    duplicates = [header for header, count in Counter(headers).items() if count > 1]
    if duplicates:
        raise ValueError("Duplicate column names: " + ", ".join(duplicates))

    missing = [header for header, (_, required) in rules.items()
               if required and header not in headers]
    unknown = [header for header in headers if header not in rules]
    problems = []
    if missing:
        problems.append("Missing required columns: " + ", ".join(missing))
    if unknown:
        problems.append("Unrecognized column names: " + ", ".join(unknown))
    if problems:
        raise ValueError(". ".join(problems) + ".")
    return headers


def check_excel_headers(file_path: str, system_type: str) -> dict:
    """Validate the first sheet and return the GUI's exact dictionary keys."""
    try:
        rules = _header_rules(system_type)
        workbook = load_workbook(file_path, read_only=True, data_only=True)
        try:
            headers = _validated_headers(workbook.worksheets[0], rules)
        finally:
            workbook.close()
    except (OSError, BadZipFile, InvalidFileException, ValueError, KeyError, IndexError) as exc:
        return {"isValid": False, "columns": [],
                "errorMessage": f"{Path(file_path).name}: {exc}"}
    return {"isValid": True, "columns": headers, "errorMessage": ""}


def _posting_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        for pattern in ("%Y/%m/%d", "%d.%m.%Y", "%Y-%m-%d"):
            try:
                return datetime.strptime(value.strip(), pattern).date()
            except ValueError:
                continue
    return None


def _table_dates_and_currency(file_path, system_type):
    rules = _header_rules(system_type)
    workbook = load_workbook(file_path, read_only=True, data_only=True)
    try:
        sheet = workbook.worksheets[0]
        columns = _validated_headers(sheet, rules)
        positions = {rules[name][0]: index for index, name in enumerate(columns)}
        date_column = positions["posting_date"]
        currency_column = positions["currency"]
        dates = []
        currencies = set()
        for row_number, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), 2):
            if all(value is None or str(value).strip() == "" for value in row):
                continue
            posting_date = _posting_date(row[date_column])
            if posting_date is not None:
                dates.append(posting_date)

            # Part B reports invalid dates at the original Excel row number.
            currency = str(row[currency_column] or "").strip().upper()
            if not re.fullmatch(r"[A-Z]{3}", currency):
                raise ValueError(f"Invalid currency code in Excel row {row_number}: {currency or 'blank'}.")
            currencies.add(currency)
        if not dates:
            raise ValueError("No valid posting dates were found.")
        if len(currencies) != 1:
            raise ValueError("Each workbook must use one transaction currency. Found: " + ", ".join(sorted(currencies)))
        return min(dates), max(dates), currencies.pop()
    except (ValueError, KeyError, IndexError) as exc:
        raise ValueError(f"{Path(file_path).name}: {exc}") from exc
    finally:
        workbook.close()


def _download_quotes(start, end, base, quote):
    query = urlencode({"base": base, "quotes": quote,
                       "from": start - timedelta(days=10), "to": end})
    request = Request(f"{FX_API}?{query}", headers={"Accept": "application/json"})
    try:
        with urlopen(request, timeout=15) as response:
            records = json.load(response, parse_float=Decimal)
    except HTTPError as exc:
        if exc.code in (400, 404, 422):
            raise ValueError(f"The exchange-rate API has no {base} to {quote} rates for that request. Check the currencies and dates.") from exc
        raise ValueError(f"The exchange-rate API request failed (HTTP {exc.code}).") from exc
    except (URLError, TimeoutError) as exc:
        raise ValueError("Could not connect to the exchange-rate API. Check your internet connection and try again.") from exc

    if not isinstance(records, list):
        raise ValueError("The exchange-rate API returned an unexpected response format.")
    quotes = {}
    for record in records:
        if record["base"] == base and record["quote"] == quote:
            rate = Decimal(str(record["rate"]))
            if not rate.is_finite() or rate <= 0:
                raise ValueError("The exchange-rate API returned an invalid rate.")
            quotes[date.fromisoformat(record["date"])] = rate
    if not quotes:
        raise ValueError(f"No {base} to {quote} exchange rates were found.")
    return quotes


def _daily_rows(start, end, base, quote):
    quotes = _download_quotes(start, end, base, quote) if base != quote else {}
    if base != quote and end > max(quotes) and end.weekday() < 5:
        raise ValueError(f"The exchange rate for {end} is unavailable. Try again later.")

    current = start
    source_date = max((day for day in quotes if day < start), default=None)
    while current <= end:
        if base == quote:
            yield current, base, quote, "1", "Both workbooks use the same currency"
        else:
            if current in quotes:
                source_date = current
            if source_date is None or current - source_date > timedelta(days=5):
                raise ValueError(f"No exchange rate is available for {current} or a recent prior trading day.")
            source = "ECB (Frankfurter API)"
            if current != source_date:
                source = f"No rate published; used the ECB rate from {source_date}"
            yield current, base, quote, format(quotes[source_date], "f"), source
        current += ONE_DAY


def fetch_daily_fx_rates(file_a_path: str, file_b_path: str,
                         output_fx_path: str = "temp/daily_fx_rates.csv") -> dict:
    """Save one quote per calendar day and return the GUI's exact keys."""
    try:
        start_a, end_a, base = _table_dates_and_currency(file_a_path, "SYS_A")
        start_b, end_b, quote = _table_dates_and_currency(file_b_path, "SYS_B")
        start, end = min(start_a, start_b), max(end_a, end_b)
        if end > date.today():
            raise ValueError(f"The latest posting date, {end}, is in the future. Its exchange rate is unavailable.")

        rows = list(_daily_rows(start, end, base, quote))
        output_path = Path(output_fx_path)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        # Publish only a complete CSV. A failed request leaves any prior file intact.
        temporary_path = None
        try:
            with NamedTemporaryFile(mode="w", encoding="utf-8-sig", newline="",
                                    dir=output_path.parent, delete=False) as temporary:
                temporary_path = Path(temporary.name)
                writer = csv.writer(temporary)
                writer.writerow(FX_FIELDS)
                writer.writerows(rows)
            os.replace(temporary_path, output_path)
        finally:
            if temporary_path is not None:
                temporary_path.unlink(missing_ok=True)
    except (OSError, BadZipFile, InvalidFileException, ValueError, KeyError,
            TypeError, IndexError, InvalidOperation) as exc:
        return {"isFxGenerated": False, "fxFilePath": "", "dateRange": "",
                "errorMessage": str(exc)}
    return {"isFxGenerated": True, "fxFilePath": str(output_path),
            "dateRange": f"{start} to {end} ({base} -> {quote})", "errorMessage": ""}


if __name__ == "__main__":
    project = Path(__file__).resolve().parent.parent
    file_a = project / "data" / "raw" / "A_2026-11.xlsx"
    file_b = project / "data" / "raw" / "B_2026-11.xlsx"
    check_a = check_excel_headers(str(file_a), "SYS_A")
    check_b = check_excel_headers(str(file_b), "SYS_B")
    print("Workbook A header check", check_a)
    print("Workbook B header check", check_b)
    if check_a["isValid"] and check_b["isValid"]:
        print("Daily exchange rates", fetch_daily_fx_rates(str(file_a), str(file_b),
                                             str(project / "temp" / "daily_fx_rates.csv")))
