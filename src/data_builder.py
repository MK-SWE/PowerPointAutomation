from decimal import Decimal
from utils import to_decimal, format_egp, format_usd

def build_flat_data(data):
    output = {}

    periods = data["periods"]

    for period_name, period_data in periods.items():

        period_label = (
            period_data.get("month")
            or period_data.get("label")
            or period_data.get("name")
            or period_name
        )
        output[f"{period_name}_month"] = period_label
        if period_name == "budget":
            output["budget"] = period_label

        fx = period_data.get("fx", {}).get("usd")

        for kpi, meta in period_data["metrics"].items():

            value = to_decimal(meta["value"])

            # base EGP value
            output[f"{kpi}_{period_name}_EGP"] = format_egp(value)

            # USD conversion
            if fx:
                usd_val = value / Decimal(str(fx))
                output[f"{kpi}_{period_name}_USD"] = format_usd(usd_val)

            # optional: keep type if needed
            output[f"{kpi}_type"] = meta["type"]

        revenue = to_decimal(period_data["metrics"].get("40", {}).get("value"))
        costs = to_decimal(period_data["metrics"].get("30", {}).get("value"))
        if revenue is not None and costs is not None:
            profit_loss = revenue - costs
            output[f"PL_{period_name}_EGP"] = format_egp(profit_loss)

            if fx:
                profit_loss_usd = profit_loss / Decimal(str(fx))
                output[f"PL_{period_name}_USD"] = format_usd(profit_loss_usd)

    if "comp_month" in output:
        output["compare_month"] = output["comp_month"]

    return output
