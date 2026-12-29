"""Read period-specific USD rates from the finance-owned Excel rate table.

Expected columns (case/spacing insensitive):
    Scenario | Period | Scope | USD Rate

Scenario: current, compared, or budget
Scope: Month or YTD
Period: a human-readable period label, e.g. Nov 2026

Keeping Scenario separate from Period allows Current and Budget to refer to the same
calendar month while carrying different exchange rates.
"""
from __future__ import annotations

import re
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

SCENARIOS = {"current", "compared", "budget"}
SCOPES = {"month", "ytd"}

ALIASES = {
    "scenario": {"scenario", "reportingrole", "periodrole", "slot"},
    "period": {"period", "periodlabel", "reportingperiod", "month"},
    "scope": {"scope", "ratetype", "basis"},
    "rate": {"usdrate", "usdexchange rate", "rate", "exchange rate", "usdrateegp"},
}


def _normalise(value: Any) -> str:
    return re.sub(r"[^a-z0-9]", "", str(value or "").strip().lower())


def _decimal(value: Any, context: str) -> Decimal:
    try:
        rate = Decimal(str(value).replace(",", "").strip())
    except (InvalidOperation, ValueError) as exc:
        raise ValueError(f"{context}: invalid USD rate {value!r}") from exc
    if not rate.is_finite() or rate <= 0:
        raise ValueError(f"{context}: USD rate must be a finite positive number")
    return rate


def load_usd_rates(
    path: Path,
    *,
    sheet_name: str = "Rates",
    header_row: int = 1,
) -> dict[tuple[str, str, str], Decimal]:
    """Return rates keyed by (scenario, normalised period label, scope)."""
    if not path.is_file():
        raise FileNotFoundError(f"USD rate workbook not found: {path}")

    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet_name not in workbook.sheetnames:
            raise ValueError(
                f"{path}: worksheet {sheet_name!r} not found. "
                f"Available sheets: {workbook.sheetnames}"
            )
        worksheet = workbook[sheet_name]
        headers = [_normalise(cell.value) for cell in worksheet[header_row]]

        def find_col(field: str) -> int:
            aliases = {_normalise(x) for x in ALIASES[field]}
            matches = [i for i, name in enumerate(headers) if name in aliases]
            if not matches:
                raise ValueError(
                    f"{path}!{sheet_name}: missing {field!r} column. "
                    "Required columns: Scenario, Period, Scope, USD Rate."
                )
            return matches[0]

        scenario_col = find_col("scenario")
        period_col = find_col("period")
        scope_col = find_col("scope")
        rate_col = find_col("rate")

        rates: dict[tuple[str, str, str], Decimal] = {}
        duplicates: list[tuple[str, str, str]] = []
        for row_number, values in enumerate(
            worksheet.iter_rows(min_row=header_row + 1, values_only=True),
            start=header_row + 1,
        ):
            if not values or not any(value is not None for value in values):
                continue
            scenario = _normalise(values[scenario_col] if scenario_col < len(values) else None)
            period = str(values[period_col] if period_col < len(values) else "").strip()
            scope = _normalise(values[scope_col] if scope_col < len(values) else None)
            raw_rate = values[rate_col] if rate_col < len(values) else None

            if scenario not in SCENARIOS:
                raise ValueError(
                    f"{path}!{sheet_name}, row {row_number}: Scenario must be "
                    f"one of {sorted(SCENARIOS)}, got {scenario!r}"
                )
            if scope not in SCOPES:
                raise ValueError(
                    f"{path}!{sheet_name}, row {row_number}: Scope must be "
                    f"'Month' or 'YTD', got {scope!r}"
                )
            if not period:
                raise ValueError(f"{path}!{sheet_name}, row {row_number}: blank Period")
            key = (scenario, _normalise(period), scope)
            if key in rates:
                duplicates.append(key)
                continue
            rates[key] = _decimal(
                raw_rate, f"{path}!{sheet_name}, row {row_number}"
            )

        if duplicates:
            display = ", ".join("/".join(key) for key in duplicates)
            raise ValueError(f"{path}!{sheet_name}: duplicate USD-rate entries: {display}")
        return rates
    finally:
        workbook.close()


def require_period_rates(
    rates: dict[tuple[str, str, str], Decimal],
    scenario: str,
    period_label: str,
) -> tuple[Decimal, Decimal]:
    """Return (month_rate, ytd_rate), failing explicitly on incomplete rate data."""
    scenario_key = _normalise(scenario)
    period_key = _normalise(period_label)
    missing = [
        scope for scope in ("month", "ytd")
        if (scenario_key, period_key, scope) not in rates
    ]
    if missing:
        raise ValueError(
            f"USD rate workbook has no {', '.join(missing)} rate for "
            f"Scenario={scenario}, Period={period_label!r}. "
            "Add the missing rows to the Rates worksheet."
        )
    return (
        rates[(scenario_key, period_key, "month")],
        rates[(scenario_key, period_key, "ytd")],
    )
