"""Generate the operational two-sheet GL mapping and eight-sheet KPI workbooks.

The Excel files remain the report templates. This module supplies their input cells,
keeps their formulas/styles intact, and asks Excel to recalculate formulas when opened.
"""
from __future__ import annotations

import argparse
import csv
import json
import logging
import re
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Iterable, Mapping, Sequence

from openpyxl import load_workbook
from openpyxl.worksheet.table import Table

from accounting_models.models import GLAccount
import accounting_models.gl_cost_accounts as cost_accounts
import accounting_models.gl_rev_accounts as revenue_accounts
import accounting_models.gl_cost_categories as cost_categories
import accounting_models.financial_statement_models as statement_models

LOG = logging.getLogger("report_generation")
ZERO = Decimal("0")
REQUIRED_PERIODS = ("current", "compared", "budget")

# Mapping rows in FinancialStatementDetailMapping. Row 42/53/54/57 are
# calculated by the template and must not be overwritten.
STATEMENT_LINE_ROWS: dict[int, tuple[int, ...]] = {
    5: statement_models.REV_SCH_NON_SCH.codes,
    6: revenue_accounts.GL_REVENUE_FROM_FUEL_PRICE_INCREASES.codes,
    # The existing combined Python model is split using the two YQ account
    # families already present in the operational mapping workbook.
    7: tuple(
        code for code in statement_models.FEES_YR_YQ.codes
        if code not in set(revenue_accounts.GL_REVENUE_FROM_FUEL_PRICE_INCREASES.codes)
    ),
    8: statement_models.ANCILLARY_REV.codes,
    9: statement_models.CHARTER.codes,
    10: statement_models.CARGO.codes,
    11: statement_models.KARNAK.codes,
    12: statement_models.OTHER_REV.codes,
}

# The ten active COGS lines correspond to the preserved legacy line definitions
# in financial_statement_models.py and the current GLAccount objects.
COGS_LINE_ROWS: dict[int, tuple[int, ...]] = {
    14: cost_accounts.GL_AIR_FUEL.codes,
    15: cost_accounts.GL_AIRCRAFT_MAINTENANCE_AND_OVERHAUL.codes,
    16: cost_accounts.GL_AIRCRAFT_RENTAL.codes,
    17: cost_accounts.GL_SUBSCRIPTIONS_TO_INTERNATIONAL_ORGANIZATIONS.codes,
    18: cost_accounts.GL_INSURANCE_EXPENSES.codes,
    19: cost_accounts.GL_EXECUTIVE_AUTHORITY_EXPENSES.codes,
    20: cost_accounts.GL_LANDING_AND_ACCOMMODATION_FEES.codes,
    21: (
        cost_accounts.GL_RECEPTION_AND_TRANSFER_EXPENSES.codes
        + cost_accounts.GL_PASSENGER_LODGING.codes
    ),
    22: cost_accounts.GL_TRANSIT_OVERFLIGHT_FEES.codes,
    23: cost_accounts.GL_SERVICES_PROVIDED_ON_AIRCRAFT.codes,
}

PRIOR_YTD_ROW_FOR_LINE = {
    5: 34, 6: 35, 7: 36, 8: 37, 9: 38, 10: 39, 11: 40, 12: 41,
    14: 43, 15: 44, 16: 45, 17: 46, 18: 47, 19: 48, 20: 49,
    21: 50, 22: 51, 23: 52, 26: 55, 27: 56,
}
BLOCK_HOUR_FIELDS = (
    "aircraft_count", "block_hours", "cycles", "pax_count",
    "load_factor", "ask_mil", "rpk_mil", "utilization",
)


@dataclass(frozen=True)
class GLRow:
    gl: int
    amount: Decimal
    source_row: int


@dataclass(frozen=True)
class PeriodConfig:
    key: str
    label: str
    ytd_label: str
    prior_ytd_label: str
    month_gl_file: Path
    prior_ytd_gl_file: Path
    usd_rate: Decimal
    prior_ytd_usd_rate: Decimal
    month_sheet: str | None = None
    prior_ytd_sheet: str | None = None


@dataclass
class PeriodData:
    config: PeriodConfig
    month_rows: list[GLRow]
    prior_ytd_rows: list[GLRow]
    month_index: dict[int, Decimal]
    prior_ytd_index: dict[int, Decimal]
    month_duplicates: list[GLRow]
    prior_ytd_duplicates: list[GLRow]


def _normalise_header(value: Any) -> str:
    return re.sub(r"[^a-z0-9]", "", str(value or "").strip().lower())


_GL_HEADERS = {"gl", "glcode", "glaccount", "glacct", "account", "accountnumber"}
_AMOUNT_HEADERS = {"amount", "balance", "accumulatedbalance"}


def _parse_gl(value: Any, path: Path, row_number: int) -> int:
    if value is None or str(value).strip() == "":
        raise ValueError(f"{path}: blank GL number at row {row_number}")
    try:
        number = Decimal(str(value).replace(",", "").strip())
    except InvalidOperation as exc:
        raise ValueError(f"{path}: invalid GL number {value!r} at row {row_number}") from exc
    if not number.is_finite() or number != number.to_integral_value():
        raise ValueError(f"{path}: GL number must be an integer at row {row_number}: {value!r}")
    return int(number)


def _parse_amount(value: Any, path: Path, row_number: int) -> Decimal:
    if value is None or str(value).strip() == "":
        return ZERO
    try:
        number = Decimal(str(value).replace(",", "").strip())
    except InvalidOperation as exc:
        raise ValueError(f"{path}: invalid amount {value!r} at row {row_number}") from exc
    if not number.is_finite():
        raise ValueError(f"{path}: amount must be finite at row {row_number}: {value!r}")
    return number


def _find_columns(headers: Sequence[Any], path: Path) -> tuple[int, int]:
    normalised = [_normalise_header(x) for x in headers]
    gl_matches = [i for i, value in enumerate(normalised) if value in _GL_HEADERS]
    amount_matches = [i for i, value in enumerate(normalised) if value in _AMOUNT_HEADERS]
    if not gl_matches or not amount_matches:
        raise ValueError(
            f"{path}: expected columns 'GL' and 'amount' (or recognised aliases); "
            f"found headers {list(headers)!r}"
        )
    return gl_matches[0], amount_matches[0]


def read_gl_file(
    path: Path,
    *,
    sheet_name: str | None = None,
    header_row: int = 1,
) -> list[GLRow]:
    """Read a SAP extract with GL and amount columns from CSV or XLSX/XLSM.

    Duplicate treatment intentionally mirrors XLOOKUP(..., match_mode=0,
    search_mode=1): the first source row for a GL number is the selected value.
    All source rows are retained for the two-sheet Table1 output and audit log.
    """
    if not path.is_file():
        raise FileNotFoundError(f"SAP GL input file does not exist: {path}")

    raw_records: list[tuple[int, Any, Any]]
    suffix = path.suffix.lower()
    if suffix == ".csv":
        with path.open("r", encoding="utf-8-sig", newline="") as handle:
            sample = handle.read(4096)
            handle.seek(0)
            try:
                dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
            except csv.Error:
                dialect = csv.excel
            reader = csv.reader(handle, dialect)
            rows = list(reader)
        if not rows:
            raise ValueError(f"{path}: file is empty")
        gl_idx, amount_idx = _find_columns(rows[header_row - 1], path)
        raw_records = [
            (i + 1, row[gl_idx] if gl_idx < len(row) else None,
             row[amount_idx] if amount_idx < len(row) else None)
            for i, row in enumerate(rows[header_row:], start=header_row)
            if row and any(str(v).strip() for v in row)
        ]
    elif suffix in {".xlsx", ".xlsm"}:
        workbook = load_workbook(path, read_only=True, data_only=True)
        try:
            if sheet_name:
                if sheet_name not in workbook.sheetnames:
                    raise ValueError(f"{path}: worksheet {sheet_name!r} not found")
                worksheet = workbook[sheet_name]
            else:
                worksheet = workbook.active
            headers = [cell.value for cell in worksheet[header_row]]
            gl_idx, amount_idx = _find_columns(headers, path)
            raw_records = []
            for row_number, values in enumerate(
                worksheet.iter_rows(min_row=header_row + 1, values_only=True),
                start=header_row + 1,
            ):
                if not values or not any(value is not None for value in values):
                    continue
                gl_value = values[gl_idx] if gl_idx < len(values) else None
                amount_value = values[amount_idx] if amount_idx < len(values) else None
                raw_records.append((row_number, gl_value, amount_value))
        finally:
            workbook.close()
    else:
        raise ValueError(f"{path}: supported SAP input formats are CSV, XLSX and XLSM")

    result: list[GLRow] = []
    for row_number, gl_value, amount_value in raw_records:
        if gl_value is None or str(gl_value).strip() == "":
            # Excel lookup cannot match a blank key; ignore empty trailing rows.
            continue
        result.append(
            GLRow(
                gl=_parse_gl(gl_value, path, row_number),
                amount=_parse_amount(amount_value, path, row_number),
                source_row=row_number,
            )
        )
    return result


def first_match_index(rows: Iterable[GLRow]) -> tuple[dict[int, Decimal], list[GLRow]]:
    """Return first-match GL values and duplicate source rows (Excel XLOOKUP semantics)."""
    index: dict[int, Decimal] = {}
    duplicates: list[GLRow] = []
    for row in rows:
        if row.gl in index:
            duplicates.append(row)
        else:
            index[row.gl] = row.amount
    return index, duplicates


def _all_accounts(module: Any) -> list[GLAccount]:
    return [
        value for value in vars(module).values()
        if isinstance(value, GLAccount)
    ]


def _all_codes(accounts: Iterable[GLAccount]) -> set[int]:
    return {code for account in accounts for code in account.codes}


def build_report_line_groups() -> tuple[dict[int, tuple[int, ...]], dict[int, bool], set[int], set[int]]:
    """Create explicit workbook report lines from the repository's GL definitions."""
    rev_accounts = _all_accounts(revenue_accounts)
    cost_account_list = _all_accounts(cost_accounts)
    all_revenue_codes = _all_codes(rev_accounts)
    all_cost_codes = _all_codes(cost_account_list)

    revenue_groups = dict(STATEMENT_LINE_ROWS)
    assigned_revenue = set(code for codes in revenue_groups.values() for code in codes)
    other_revenue = tuple(sorted(all_revenue_codes - assigned_revenue))
    revenue_groups[26] = other_revenue

    cost_groups = dict(COGS_LINE_ROWS)
    assigned_cogs = set(code for codes in cost_groups.values() for code in codes)
    cost_groups[27] = tuple(sorted(all_cost_codes - assigned_cogs))

    groups = {**revenue_groups, **cost_groups}
    revenue_flags = {row: True for row in revenue_groups}
    revenue_flags.update({row: False for row in cost_groups})

    owners: dict[int, int] = {}
    for row_number, codes in groups.items():
        for code in codes:
            previous = owners.get(code)
            if previous is not None:
                raise ValueError(
                    f"GL {code} is assigned to multiple 8-sheet lines: "
                    f"rows {previous} and {row_number}. Resolve the mapping in Python."
                )
            owners[code] = row_number

    if not other_revenue:
        raise ValueError("No remaining revenue GL codes exist for row 26 (Other non Operating Revenues).")
    if not cost_groups[27]:
        LOG.warning("No remaining expense GL codes exist for row 27 (G&A Expenses).")

    known_codes = all_revenue_codes | all_cost_codes
    return groups, revenue_flags, all_revenue_codes, all_cost_codes


def _positive_report_amount(index: Mapping[int, Decimal], codes: Iterable[int], revenue: bool) -> Decimal:
    total = sum((index.get(code, ZERO) for code in set(codes)), ZERO)
    # The Excel mapping workbook reverses revenue balances for reporting.
    return -total if revenue else total


def _period_from_json(
    key: str,
    value: Mapping[str, Any],
    root_dir: Path,
) -> PeriodConfig:
    required = ("label", "month_gl_file", "prior_ytd_gl_file", "usd_rate")
    missing = [field for field in required if not value.get(field)]
    if missing:
        raise ValueError(f"periods.{key}: missing required settings: {', '.join(missing)}")

    def resolve_file(field: str) -> Path:
        return (root_dir / str(value[field])).resolve()

    rate = Decimal(str(value["usd_rate"]))
    prior_rate = Decimal(str(value.get("prior_ytd_usd_rate", value["usd_rate"])))
    if rate <= ZERO or prior_rate <= ZERO:
        raise ValueError(f"periods.{key}: USD rates must be greater than zero")

    return PeriodConfig(
        key=key,
        label=str(value["label"]),
        ytd_label=str(value.get("ytd_label", f"YTD {value['label']}")),
        prior_ytd_label=str(value.get("prior_ytd_label", "Prior YTD")),
        month_gl_file=resolve_file("month_gl_file"),
        prior_ytd_gl_file=resolve_file("prior_ytd_gl_file"),
        usd_rate=rate,
        prior_ytd_usd_rate=prior_rate,
        month_sheet=value.get("month_sheet"),
        prior_ytd_sheet=value.get("prior_ytd_sheet"),
    )


def load_period_data(config: PeriodConfig, header_row: int = 1) -> PeriodData:
    month_rows = read_gl_file(
        config.month_gl_file, sheet_name=config.month_sheet, header_row=header_row
    )
    prior_rows = read_gl_file(
        config.prior_ytd_gl_file, sheet_name=config.prior_ytd_sheet, header_row=header_row
    )
    month_index, month_duplicates = first_match_index(month_rows)
    prior_index, prior_duplicates = first_match_index(prior_rows)
    return PeriodData(
        config, month_rows, prior_rows, month_index, prior_index,
        month_duplicates, prior_duplicates,
    )


def _excel_number(value: Decimal) -> int | float:
    if value == value.to_integral_value():
        return int(value)
    return float(value)


def _write_input_cell(worksheet: Any, address: str, value: Any) -> None:
    """Write only to an input/value cell; never overwrite a template formula."""
    cell = worksheet[address]
    if isinstance(cell.value, str) and cell.value.startswith("="):
        return
    if isinstance(value, Decimal):
        value = _excel_number(value)
    cell.value = value


def _set_recalculation(workbook: Any) -> None:
    workbook.calculation.calcMode = "auto"
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True


def _period_indices(periods: Mapping[str, PeriodData]) -> dict[str, dict[str, dict[int, Decimal]]]:
    return {
        key: {"month": period.month_index, "prior_ytd": period.prior_ytd_index}
        for key, period in periods.items()
    }


def _mapped_total(
    index: Mapping[int, Decimal],
    codes: Iterable[int],
    revenue: bool,
) -> Decimal:
    return _positive_report_amount(index, codes, revenue)


def _reconcile(period: PeriodData, known_codes: set[int], output_dir: Path) -> dict[str, Any]:
    unknown_month = sorted(set(period.month_index) - known_codes)
    unknown_ytd = sorted(set(period.prior_ytd_index) - known_codes)
    details: list[dict[str, Any]] = []
    for label, rows, duplicates, unknown in (
        ("month", period.month_rows, period.month_duplicates, set(unknown_month)),
        ("prior_ytd", period.prior_ytd_rows, period.prior_ytd_duplicates, set(unknown_ytd)),
    ):
        duplicate_keys = {row.gl for row in duplicates}
        for row in rows:
            if row.gl in unknown:
                status = "UNMAPPED"
            elif row.gl in duplicate_keys and row in duplicates:
                status = "DUPLICATE_IGNORED_AFTER_FIRST"
            else:
                status = "MAPPED"
            if status != "MAPPED":
                details.append({
                    "dataset": label, "source_row": row.source_row,
                    "GL": row.gl, "amount": str(row.amount), "status": status,
                })

    output_dir.mkdir(parents=True, exist_ok=True)
    csv_path = output_dir / f"reconciliation_{period.config.key}.csv"
    with csv_path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(
            handle, fieldnames=["dataset", "source_row", "GL", "amount", "status"]
        )
        writer.writeheader()
        writer.writerows(details)

    summary = {
        "period": period.config.key,
        "month_rows": len(period.month_rows),
        "month_unique_gls": len(period.month_index),
        "month_duplicate_rows": len(period.month_duplicates),
        "month_unmapped_gls": unknown_month,
        "prior_ytd_rows": len(period.prior_ytd_rows),
        "prior_ytd_unique_gls": len(period.prior_ytd_index),
        "prior_ytd_duplicate_rows": len(period.prior_ytd_duplicates),
        "prior_ytd_unmapped_gls": unknown_ytd,
        "duplicate_policy": "first source occurrence wins (Excel XLOOKUP search_mode=1)",
        "detail_csv": str(csv_path),
    }
    (output_dir / f"reconciliation_{period.config.key}.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    return summary


def _populate_mapping_sheet(
    workbook: Any,
    periods: Mapping[str, PeriodData],
    groups: Mapping[int, tuple[int, ...]],
    revenue_flags: Mapping[int, bool],
) -> None:
    ws = workbook["FinancialStatementDetailMapping"]
    current = periods["current"].config
    compared = periods["compared"].config
    budget = periods["budget"].config

    # Period labels and exchange rates are configuration, not hard-coded constants.
    for address, value in {
        "B2": float(current.usd_rate),
        "H2": float(budget.usd_rate),
        "N2": float(compared.usd_rate),
        "B4": current.label,
        "E4": current.ytd_label,
        "H4": budget.label,
        "K4": budget.ytd_label,
        "N4": compared.label,
        "Q4": compared.ytd_label,
        "B33": current.prior_ytd_label,
        "E33": budget.prior_ytd_label,
        "H33": compared.prior_ytd_label,
    }.items():
        _write_input_cell(ws, address, value)

    # Each period has month and previous-YTD GL extracts.
    columns = {
        "current": {"month_egp": "B", "month_usd": "C", "ytd_egp": "E", "ytd_usd": "F",
                    "prior_egp": "B", "prior_usd": "C"},
        "budget": {"month_egp": "H", "month_usd": "I", "ytd_egp": "K", "ytd_usd": "L",
                   "prior_egp": "E", "prior_usd": "F"},
        "compared": {"month_egp": "N", "month_usd": "O", "ytd_egp": "Q", "ytd_usd": "R",
                     "prior_egp": "H", "prior_usd": "I"},
    }

    for period_key, period in periods.items():
        col = columns[period_key]
        for line_row, codes in groups.items():
            is_revenue = revenue_flags[line_row]
            month_egp = _mapped_total(period.month_index, codes, is_revenue)
            prior_egp = _mapped_total(period.prior_ytd_index, codes, is_revenue)
            month_usd = month_egp / period.config.usd_rate
            prior_usd = prior_egp / period.config.prior_ytd_usd_rate
            ytd_egp = prior_egp + month_egp
            ytd_usd = prior_usd + month_usd

            _write_input_cell(ws, f"{col['month_egp']}{line_row}", month_egp)
            _write_input_cell(ws, f"{col['month_usd']}{line_row}", month_usd)
            _write_input_cell(ws, f"{col['ytd_egp']}{line_row}", ytd_egp)
            _write_input_cell(ws, f"{col['ytd_usd']}{line_row}", ytd_usd)

            prior_row = PRIOR_YTD_ROW_FOR_LINE.get(line_row)
            if prior_row is not None:
                _write_input_cell(ws, f"{col['prior_egp']}{prior_row}", prior_egp)
                _write_input_cell(ws, f"{col['prior_usd']}{prior_row}", prior_usd)


def _get_category_codes(category: Any) -> tuple[int, ...]:
    return tuple(
        code for account in category.gl_accounts for code in account.codes
    )


def _populate_block_hours(workbook: Any, operational: Mapping[str, Any]) -> None:
    values = operational.get("block_hours", {})
    if "BlockHours" not in workbook.sheetnames:
        return
    ws = workbook["BlockHours"]
    month_cols = {"compared": "B", "current": "C", "budget": "E"}
    ytd_cols = {"compared": "I", "current": "J", "budget": "L"}
    for period_key in REQUIRED_PERIODS:
        period_data = values.get(period_key, {})
        for scope, column_map in (("month", month_cols), ("ytd", ytd_cols)):
            field_values = period_data.get(scope, {})
            column = column_map[period_key]
            for offset, field in enumerate(BLOCK_HOUR_FIELDS, start=3):
                if field in field_values and field_values[field] is not None:
                    _write_input_cell(ws, f"{column}{offset}", field_values[field])


def _populate_fuel_barrels(workbook: Any, operational: Mapping[str, Any]) -> None:
    values = operational.get("fuel_barrels", {})
    for sheet_name in ("Fuel EGP", "Fuel USD"):
        if sheet_name not in workbook.sheetnames:
            continue
        ws = workbook[sheet_name]
        month_cols = {"compared": "B", "current": "C", "budget": "E"}
        ytd_cols = {"compared": "I", "current": "J", "budget": "L"}
        for period_key in REQUIRED_PERIODS:
            period_data = values.get(period_key, {})
            for scope, column_map in (("month", month_cols), ("ytd", ytd_cols)):
                value = period_data.get(scope)
                if value is not None:
                    _write_input_cell(ws, f"{column_map[period_key]}6", value)


def _populate_wages_and_expenses(workbook: Any, periods: Mapping[str, PeriodData]) -> None:
    wage_categories = (
        cost_categories.CAT_CASH_WAGES,
        cost_categories.CAT_IN_KIND_BENEFITS,
        cost_categories.CAT_SOCIAL_INSURANCE,
    )
    wage_code_groups = tuple(_get_category_codes(category) for category in wage_categories)

    all_cost_codes = _all_codes(_all_accounts(cost_accounts))
    expenses_detail = {
        5: cost_accounts.GL_AIRCRAFT_MAINTENANCE_AND_OVERHAUL.codes,
        6: cost_accounts.GL_TRAVEL_AND_TRANSPORTATION_ALLOWANCE.codes,
        7: cost_accounts.GL_AIRCRAFT_RENTAL.codes,
        8: cost_accounts.GL_SUBSCRIPTIONS_TO_INTERNATIONAL_ORGANIZATIONS.codes,
        9: cost_accounts.GL_INSURANCE_EXPENSES.codes,
        17: cost_accounts.GL_EXECUTIVE_AUTHORITY_EXPENSES.codes,
        18: cost_accounts.GL_LANDING_AND_ACCOMMODATION_FEES.codes,
        19: (
            cost_accounts.GL_RECEPTION_AND_TRANSFER_EXPENSES.codes
            + cost_accounts.GL_PASSENGER_LODGING.codes
        ),
        20: cost_accounts.GL_TRANSIT_OVERFLIGHT_FEES.codes,
        21: cost_accounts.GL_SERVICES_PROVIDED_ON_AIRCRAFT.codes,
    }
    specifically_accounted = set(
        code for codes in expenses_detail.values() for code in codes
    )
    expenses_detail[11] = tuple(sorted(all_cost_codes - specifically_accounted))

    if "Wages" in workbook.sheetnames:
        wage_ws = workbook["Wages"]
        wage_columns = {
            "current": ("D", "N"), "compared": ("E", "O"), "budget": ("B", "L")
        }
        for period_key, period in periods.items():
            month_col, ytd_col = wage_columns[period_key]
            for row_number, codes in enumerate(wage_code_groups, start=5):
                month_egp = _mapped_total(period.month_index, codes, False)
                ytd_egp = month_egp + _mapped_total(period.prior_ytd_index, codes, False)
                _write_input_cell(wage_ws, f"{month_col}{row_number}", month_egp)
                _write_input_cell(wage_ws, f"{ytd_col}{row_number}", ytd_egp)

    if "Expenses" in workbook.sheetnames:
        expenses_ws = workbook["Expenses"]
        expense_columns = {
            "current": ("D", "N"), "compared": ("E", "O"), "budget": ("B", "L")
        }
        for period_key, period in periods.items():
            month_col, ytd_col = expense_columns[period_key]
            for row_number, codes in expenses_detail.items():
                month_egp = _mapped_total(period.month_index, codes, False)
                prior_egp = _mapped_total(period.prior_ytd_index, codes, False)
                month_usd = month_egp / period.config.usd_rate
                ytd_usd = (
                    month_egp + prior_egp
                ) / period.config.usd_rate
                _write_input_cell(expenses_ws, f"{month_col}{row_number}", month_usd)
                _write_input_cell(expenses_ws, f"{ytd_col}{row_number}", ytd_usd)


def generate_eight_sheet_workbook(
    template_path: Path,
    output_path: Path,
    periods: Mapping[str, PeriodData],
    operational: Mapping[str, Any],
    manual_cells: Mapping[str, Any] | None = None,
) -> None:
    required_sheets = {
        "FinancialStatementDetailMapping", "BlockHours", "FinancialStatementDetails",
        "Revenue", "Fuel EGP", "Fuel USD", "Expenses", "Wages",
    }
    workbook = load_workbook(template_path)
    missing = required_sheets - set(workbook.sheetnames)
    if missing:
        raise ValueError(f"Eight-sheet template is missing worksheets: {sorted(missing)}")

    groups, revenue_flags, _, _ = build_report_line_groups()
    _populate_mapping_sheet(workbook, periods, groups, revenue_flags)
    _populate_block_hours(workbook, operational)
    _populate_fuel_barrels(workbook, operational)
    _populate_wages_and_expenses(workbook, periods)

    # Explicit manual adjustments remain possible and are never silently overwritten.
    for sheet_name, cells in (manual_cells or {}).items():
        if sheet_name not in workbook.sheetnames:
            raise ValueError(f"manual_cells references unknown sheet {sheet_name!r}")
        for address, value in cells.items():
            workbook[sheet_name][address] = value

    _set_recalculation(workbook)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    workbook.close()


def generate_two_sheet_workbook(
    template_path: Path,
    output_path: Path,
    period: PeriodData,
) -> None:
    workbook = load_workbook(template_path)
    if "فعلى حالى" not in workbook.sheetnames or "Sheet1" not in workbook.sheetnames:
        raise ValueError("Two-sheet template must contain 'فعلى حالى' and 'Sheet1'")

    mapping_ws = workbook["فعلى حالى"]
    if "Table1" not in mapping_ws.tables:
        raise ValueError("Worksheet 'فعلى حالى' does not contain the expected Table1 input table")
    table: Table = mapping_ws.tables["Table1"]
    old_ref = table.ref
    old_end = int(old_ref.split(":")[1][1:])

    # Keep the raw SAP signs and original row order. The Excel formulas in the
    # template perform the same revenue sign reversal and first-match lookups.
    header_gl = mapping_ws["H1"].value or "G/L acct"
    header_amount = mapping_ws["I1"].value or "    Accumulated balance"
    mapping_ws["H1"] = header_gl
    mapping_ws["I1"] = header_amount
    new_end = max(2, len(period.month_rows) + 1)
    for row_number in range(2, max(old_end, new_end) + 1):
        if row_number <= len(period.month_rows) + 1:
            row = period.month_rows[row_number - 2]
            mapping_ws.cell(row_number, 8, row.gl)
            mapping_ws.cell(row_number, 9, _excel_number(row.amount))
        else:
            mapping_ws.cell(row_number, 8).value = None
            mapping_ws.cell(row_number, 9).value = None

    table.ref = f"H1:I{new_end}"
    if table.autoFilter is not None:
        table.autoFilter.ref = table.ref

    # The detail report has one active-period column by design. Generate one
    # copy per selected period instead of changing its proven two-sheet layout.
    sheet1 = workbook["Sheet1"]
    for address in ("B5", "B28", "B56", "B85", "B112", "B135", "B159"):
        _write_input_cell(sheet1, address, period.config.label)

    _set_recalculation(workbook)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    workbook.close()


def run(config_path: Path, two_sheet_period_override: str | None = None) -> list[Path]:
    config_path = config_path.resolve()
    config = json.loads(config_path.read_text(encoding="utf-8"))
    root_dir = (config_path.parent / config.get("project_root", "..")).resolve()
    template_config = config["templates"]
    output_dir = (root_dir / config.get("output_dir", "data/output")).resolve()

    period_configs = {
        key: _period_from_json(key, config["periods"][key], root_dir)
        for key in REQUIRED_PERIODS
    }
    header_row = int(config.get("input", {}).get("header_row", 1))
    period_data = {
        key: load_period_data(value, header_row=header_row)
        for key, value in period_configs.items()
    }

    all_known_codes = (
        _all_codes(_all_accounts(cost_accounts))
        | _all_codes(_all_accounts(revenue_accounts))
    )
    reconciliation = {
        key: _reconcile(value, all_known_codes, output_dir)
        for key, value in period_data.items()
    }

    eight_template = (root_dir / template_config["eight_sheet"]).resolve()
    two_template = (root_dir / template_config["two_sheet"]).resolve()
    eight_output = (root_dir / template_config.get(
        "eight_sheet_output", "data/output/financial_kpi_report.xlsx"
    )).resolve()
    if not eight_output.is_absolute():
        eight_output = root_dir / eight_output

    operational = config.get("operational", {})
    manual_cells = config.get("manual_cells", {})
    generate_eight_sheet_workbook(
        eight_template, eight_output, period_data, operational, manual_cells
    )

    selected = two_sheet_period_override or config.get("two_sheet_periods", "current")
    if selected == "all":
        selected_periods = REQUIRED_PERIODS
    elif selected in REQUIRED_PERIODS:
        selected_periods = (selected,)
    else:
        raise ValueError("two_sheet_periods must be 'current', 'compared', 'budget', or 'all'")

    base_output = (root_dir / template_config.get(
        "two_sheet_output", "data/output/financial_analysis_mapping.xlsx"
    )).resolve()
    generated = [eight_output]
    for key in selected_periods:
        if selected == "all":
            output_path = base_output.with_name(
                f"{base_output.stem}_{key}{base_output.suffix}"
            )
        else:
            output_path = base_output
        generate_two_sheet_workbook(two_template, output_path, period_data[key])
        generated.append(output_path)

    (output_dir / "run_summary.json").write_text(
        json.dumps({
            "generated_files": [str(path) for path in generated],
            "two_sheet_periods": list(selected_periods),
            "reconciliation": reconciliation,
            "note": (
                "Excel formulas are preserved and set to full recalculation "
                "when opened in Excel. Formula-result equivalence still requires "
                "populated gold-standard reference extracts."
            ),
        }, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return generated


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Generate the eight-sheet KPI workbook and two-sheet GL mapping workbook."
    )
    parser.add_argument(
        "--config", type=Path, default=Path("config/reporting.json"),
        help="Path to the three-period JSON configuration.",
    )
    parser.add_argument(
        "--two-sheet-period", choices=(*REQUIRED_PERIODS, "all"),
        help="Override config and select one period or generate all three two-sheet outputs.",
    )
    parser.add_argument("--verbose", action="store_true")
    args = parser.parse_args()

    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.INFO,
        format="%(levelname)s %(message)s",
    )
    outputs = run(args.config, args.two_sheet_period)
    for path in outputs:
        print(f"Generated: {path}")


if __name__ == "__main__":
    main()
