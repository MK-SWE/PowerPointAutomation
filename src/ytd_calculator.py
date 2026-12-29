"""Cumulative USD conversion rules for monthly and YTD reporting.

YTD is not retranslated at a single or average exchange rate. Each month's EGP
amount is converted using that month's USD rate, then added to the previous
month's cumulative USD amount.
"""
from decimal import Decimal, InvalidOperation


ZERO = Decimal("0")


def _positive_rate(rate: Decimal | int | str) -> Decimal:
    try:
        value = rate if isinstance(rate, Decimal) else Decimal(str(rate))
    except InvalidOperation as exc:
        raise ValueError(f"Invalid USD exchange rate: {rate!r}") from exc
    if not value.is_finite() or value <= ZERO:
        raise ValueError(f"USD exchange rate must be finite and positive: {rate!r}")
    return value


def monthly_usd(month_egp: Decimal | int | str, month_rate: Decimal | int | str) -> Decimal:
    """Convert only the current month's EGP amount using that month's rate."""
    amount = month_egp if isinstance(month_egp, Decimal) else Decimal(str(month_egp))
    if not amount.is_finite():
        raise ValueError(f"Monthly EGP amount must be finite: {month_egp!r}")
    return amount / _positive_rate(month_rate)


def cumulative_ytd_usd(
    previous_month_ytd_usd: Decimal | int | str,
    current_month_egp: Decimal | int | str,
    current_month_rate: Decimal | int | str,
) -> Decimal:
    """Previous month YTD USD + current month's EGP converted at current rate."""
    previous = (
        previous_month_ytd_usd
        if isinstance(previous_month_ytd_usd, Decimal)
        else Decimal(str(previous_month_ytd_usd))
    )
    if not previous.is_finite():
        raise ValueError(
            f"Previous month YTD USD must be finite: {previous_month_ytd_usd!r}"
        )
    return previous + monthly_usd(current_month_egp, current_month_rate)
