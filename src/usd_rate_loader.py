"""Read USD exchange rates from a two-column workbook: Month | Rate.

Month may be an Excel date or a month label such as "Oct 2026", "Oct-26",
"Oct26", or "2026-10". The loader canonicalises these to YYYY-MM and rejects
duplicate or invalid month rows instead of silently picking one.
"""
from __future__ import annotations

import re
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

from dateutil import parser as date_parser
from openpyxl import load_workbook


def _normalise_header(value: Any) -> str:
    return re.sub(r"[^a-z0-9]", "", str(value or "").strip().lower())


def _month_key(value: Any, context: str) -> str:
    if isinstance(value, datetime):
        return value.strftime("%Y-%m")
    if isinstance(value, date):
        return value.strftime("%Y-%m")

    raw = str(value or "").strip()
    if not raw:
        raise ValueError(f"{context}: Month is blank")

    # Explicit formats avoid dateutil interpreting "Oct26" as a day in the
    # current year instead of October 2026.
    for fmt in (
        "%b%y", "%b-%y", "%b %y", "%B%y", "%B-%y", "%B %y",
        "%b%Y", "%b-%Y", "%b %Y", "%B%Y", "%B-%Y", "%B %Y",
        "%Y-%m", "%Y/%m", "%m/%Y", "%m-%Y",
    ):
        try:
            return datetime.strptime(raw, fmt).strftime("%Y-%m")
        except ValueError:
            pass

    try:
        parsed = date_parser.parse(raw, default=datetime(2000, 1, 1))
    except (ValueError, OverflowError) as exc:
        raise ValueError(
            f"{context}: cannot interpret Month value {value!r}. "
            "Use an Excel date or a label such as 'Oct 2026'."
        ) from exc
    return parsed.strftime("%Y-%m")


def load_usd_rates(
    path: Path,
    *,
    sheet_name: str | None = None,
    header_row: int = 1,
) -> dict[str, Decimal]:
    """Return {YYYY-MM: rate} from a Month | Rate worksheet."""
    if not path.is_file():
        raise FileNotFoundError(f"USD rate workbook not found: {path}")

    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet_name:
            if sheet_name not in workbook.sheetnames:
                raise ValueError(
                    f"{path}: worksheet {sheet_name!r} not found. "
                    f"Available worksheets: {workbook.sheetnames}"
                )
            worksheet = workbook[sheet_name]
        else:
            worksheet = workbook.active

        headers = [_normalise_header(cell.value) for cell in worksheet[header_row]]
        month_columns = [
            index for index, header in enumerate(headers)
            if header in {"month", "period", "monthyear", "reportingmonth"}
        ]
        rate_columns = [
            index for index, header in enumerate(headers)
            if header in {"rate", "usdrate", "usdexchangerate", "exchangerate"}
        ]
        if not month_columns or not rate_columns:
            raise ValueError(
                f"{path}!{worksheet.title}: expected exactly the columns "
                "'Month' and 'Rate'. Found: {headers!r}"
            )
        month_col, rate_col = month_columns[0], rate_columns[0]

        rates: dict[str, Decimal] = {}
        for row_number, values in enumerate(
            worksheet.iter_rows(min_row=header_row + 1, values_only=True),
            start=header_row + 1,
        ):
            if not values or not any(value is not None for value in values):
                continue
            month_value = values[month_col] if month_col < len(values) else None
            rate_value = values[rate_col] if rate_col < len(values) else None
            context = f"{path}!{worksheet.title}, row {row_number}"

            if month_value is None or str(month_value).strip() == "":
                raise ValueError(f"{context}: Month is blank")
            month = _month_key(month_value, context)
            if month in rates:
                raise ValueError(
                    f"{context}: duplicate exchange rate for {month}. "
                    "Each month must appear exactly once."
                )
            try:
                rate = Decimal(str(rate_value).replace(",", "").strip())
            except (InvalidOperation, ValueError) as exc:
                raise ValueError(f"{context}: invalid USD rate {rate_value!r}") from exc
            if not rate.is_finite() or rate <= 0:
                raise ValueError(
                    f"{context}: USD rate must be a finite positive number, got {rate_value!r}"
                )
            rates[month] = rate

        if not rates:
            raise ValueError(f"{path}!{worksheet.title}: no monthly USD rates were found")
        return rates
    finally:
        workbook.close()


def get_month_rate(rates: dict[str, Decimal], month: Any) -> Decimal:
    """Resolve a configured reporting month to its USD rate."""
    month_key = _month_key(month, "Selected reporting period")
    try:
        return rates[month_key]
    except KeyError as exc:
        available = ", ".join(sorted(rates))
        raise ValueError(
            f"No USD rate was found for {month!r} ({month_key}). "
            f"Months available in the rate workbook: {available}"
        ) from exc
