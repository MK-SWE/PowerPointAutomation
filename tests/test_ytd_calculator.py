"""Regression tests for the cumulative USD conversion rule."""
import unittest
from decimal import Decimal

from ytd_calculator import cumulative_ytd_usd, monthly_usd


class CumulativeUsdTests(unittest.TestCase):
    def test_current_ytd_adds_current_month_usd_to_previous_ytd_usd(self) -> None:
        result = cumulative_ytd_usd(
            previous_month_ytd_usd=Decimal("100.00"),
            current_month_egp=Decimal("520.00"),
            current_month_rate=Decimal("52.00"),
        )
        self.assertEqual(result, Decimal("110.00"))

    def test_uses_each_month_rate_not_a_single_average_rate(self) -> None:
        prior_month_usd = monthly_usd(Decimal("490.00"), Decimal("49.00"))
        current_ytd = cumulative_ytd_usd(
            previous_month_ytd_usd=prior_month_usd,
            current_month_egp=Decimal("520.00"),
            current_month_rate=Decimal("52.00"),
        )
        self.assertEqual(current_ytd, Decimal("20"))
        self.assertNotEqual(current_ytd, (Decimal("490") + Decimal("520")) / Decimal("52"))

    def test_month_usd_is_not_rounded_implicitly(self) -> None:
        self.assertEqual(
            monthly_usd(Decimal("1"), Decimal("3")),
            Decimal("1") / Decimal("3"),
        )

    def test_rejects_zero_rate(self) -> None:
        with self.assertRaises(ValueError):
            monthly_usd(Decimal("100"), Decimal("0"))

    def test_rejects_non_finite_previous_ytd(self) -> None:
        with self.assertRaises(ValueError):
            cumulative_ytd_usd(Decimal("NaN"), Decimal("100"), Decimal("50"))


if __name__ == "__main__":
    unittest.main()
