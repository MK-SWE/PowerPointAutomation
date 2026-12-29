"""Generate the GL mapping workbook and the eight-sheet KPI workbook.

Project layout:
    repo/
      src/
      data/
        system_data/
        templates/
        output/
        reporting_config.json

The uploaded Excel templates are kept as templates. This module writes only input
cells and source tables, preserves existing formulas/formatting, and requests a full
recalculation when Excel opens the generated files.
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
import accounting_models.gl_rev_categories as revenue_categories
import accounting_models.financial_statement_models as statement_models
from usd_rate_loader import get_month_rate, load_usd_rates
from ytd_calculator import cumulative_ytd_usd, monthly_usd

LOG = logging.getLogger("report_generation")
ZERO = Decimal("0")
PERIOD_KEYS = ("current", "compared", "budget")

# The 8-sheet financial statement template uses these rows for its ten COGS lines.
# Account definitions are reused from the existing Python catalogue; GL codes are
# deliberately not redefined here.
COGS_LINE_ACCOUNTS: dict[int, tuple[GLAccount, ...]] = {
    14: (cost_accounts.GL_AIR_FUEL,),
    15: (cost_accounts.GL_AIRCRAFT_MAINTENANCE_AND_OVERHAUL,),
    16: (cost_accounts.GL_AIRCRAFT_RENTAL,),
    17: (cost_accounts.GL_SUBSCRIPTIONS_TO_INTERNATIONAL_ORGANIZATIONS,),
    18: (cost_accounts.GL_INSURANCE_EXPENSES,),
    19: (cost_accounts.GL_EXECUTIVE_AUTHORITY_EXPENSES,),
    20: (cost_accounts.GL_LANDING_AND_ACCOMMODATION_FEES,),
    21: (
        cost_accounts.GL_RECEPTION_AND_TRANSFER_EXPENSES,
        cost_accounts.GL_PASSENGER_LODGING,
    ),
    22: (cost_accounts.GL_TRANSIT_OVERFLIGHT_FEES,),
    23: (cost_accounts.GL_SERVICES_PROVIDED_ON_AIRCRAFT,),
}

OPERATING_REVENUE_FIXED_LINES: dict[int, tuple[GLAccount, ...]] = {
    5: (statement_models.REV_SCH_NON_SCH,),
    8: (statement_models.ANCILLARY_REV,),
    9: (statement_models.CHARTER,),
    10: (statement_models.CARGO,),
    11: (statement_models.KARNAK,),
    12: (statement_models.OTHER_REV,),
}

OPENING_YTD_ROWS = {
    5: 34, 6: 35, 7: 36, 8: 37, 9: 38, 10: 39, 11: 40, 12: 41,
    14: 43, 15: 44, 16: 45, 17: 46, 18: 47, 19: 48, 20: 49,
    21: 50, 22: 51, 23: 52, 26: 55, 27: 56,
}

# These are input cells in BlockHours. Difference/derived cells remain formulas.
KPI_TEMPLATE_CELLS = {
    "aircraft_count": (3, 3),
    "block_hours": (4, 4),
    "cycles": (5, 5),
    "pax_count": (6, 6),
    "load_factor": (7, 7),
    "ask_mil": (8, 8),
    "rpk_mil": (9, 9),
    "utilization": (10, 10),
}
BLOCK_HOUR_COLS = {
    "compared": {"month": "B", "ytd": "I"},
    "current": {"month": "C", "ytd": "J"},
    "budget": {"month": "E", "ytd": "L"},
}
FUEL_COLS = {
    "compared": {"month": "B", "ytd": "I"},
    "current": {"month": "C", "ytd": "J"},
    "budget": {"month": "E", "ytd": "L"},
}

# Expense detail rows in the eight-sheet Expenses worksheet.
EXPENSE_LINE_ACCOUNTS: dict[int, tuple[GLAccount, ...]] = {
    5: (cost_accounts.GL_AIRCRAFT_MAINTENANCE_AND_OVERHAUL,),
    6: (cost_accounts.GL_TRAVEL_AND_TRANSPORTATION_ALLOWANCE,),
    7: (cost_accounts.GL_AIRCRAFT_RENTAL,),
    8: (cost_accounts.GL_SUBSCRIPTIONS_TO_INTERNATIONAL_ORGANIZATIONS,),
    9: (cost_accounts.GL_INSURANCE_EXPENSES,),
    17: (cost_accounts.GL_EXECUTIVE_AUTHORITY_EXPENSES,),
    18: (cost_accounts.GL_LANDING_AND_ACCOMMODATION_FEES,),
    19: (
        cost_accounts.GL_RECEPTION_AND_TRANSFER_EXPENSES,
        cost_accounts.GL_PASSENGER_LODGING,
    ),
    20: (cost_accounts.GL_TRANSIT_OVERFLIGHT_FEES,),
    21: (cost_accounts.GL_SERVICES_PROVIDED_ON_AIRCRAFT,),
}
EXPENSE_MONTH_COLS = {"current": "D", "compared": "E", "budget": "B"}
EXPENSE_YTD_COLS = {"current": "N", "compared": "O", "budget": "L"}
WAGE_MONTH_COLS = {"current": "D", "compared": "E", "budget": "B"}
WAGE_YTD_COLS = {"current": "N", "compared": "O", "budget": "L"}

GL_HEADER_NAMES = {"gl", "glcode", "glaccount", "glacct", "account", "accountnumber"}
AMOUNT_HEADER_NAMES = {"amount", "balance", "accumulatedbalance"}


@dataclass(frozen=True)
class GLRow:
    gl: int
    amount: Decimal
    source_row: int


@dataclass(frozen=True)
class PeriodSettings:
    key: str
    label: str
    ytd_label: str
    gl_file: Path
    gl_sheet: str | None
    opening_ytd_file: Path | None
    opening_ytd_sheet: str | None
    opening_ytd_usd_file: Path | None
    opening_ytd_usd_sheet: str | None
    month_usd_rate: Decimal


@dataclass
class PeriodData:
    settings: PeriodSettings
    month_rows: list[GLRow]
    month_index: dict[int, Decimal]
    month_duplicates: list[GLRow]
    opening_ytd_rows: list[GLRow] | None
    opening_ytd_index: dict[int, Decimal] | None
    opening_ytd_duplicates: list[GLRow]
    opening_ytd_usd_rows: list[GLRow] | None
    opening_ytd_usd_index: dict[int, Decimal] | None
    opening_ytd_usd_duplicates: list[GLRow]


def _norm(value: Any) -> str:
    return re.sub(r"[^a-z0-9]", "", str(value or "").strip().lower())


def _decimal(value: Any, *, context: str) -> Decimal:
    if value is None or str(value).strip() == "":
        return ZERO
    try:
        number = Decimal(str(value).replace(",", "").strip())
    except InvalidOperation as exc:
        raise ValueError(f"{context}: invalid number {value!r}") from exc
    if not number.is_finite():
        raise ValueError(f"{context}: number must be finite, got {value!r}")
    return number


def _gl_number(value: Any, *, context: str) -> int:
    number = _decimal(value, context=context)
    if number != number.to_integral_value():
        raise ValueError(f"{context}: GL must be a whole number, got {value!r}")
    return int(number)


def _find_header_columns(headers: Sequence[Any], path: Path) -> tuple[int, int]:
    normalised = [_norm(value) for value in headers]
    gl_candidates = [i for i, name in enumerate(normalised) if name in GL_HEADER_NAMES]
    amount_candidates = [i for i, name in enumerate(normalised) if name in AMOUNT_HEADER_NAMES]
    if not gl_candidates or not amount_candidates:
        raise ValueError(
            f"{path}: expected GL and amount columns. "
            f"Headers found: {list(headers)!r}"
        )
    return gl_candidates[0], amount_candidates[0]


def read_gl_rows(
    path: Path,
    *,
    sheet_name: str | None = None,
    header_row: int = 1,
) -> list[GLRow]:
    """Read the SAP extract while preserving source order and duplicate rows."""
    if not path.is_file():
        raise FileNotFoundError(f"SAP GL input not found: {path}")

    suffix = path.suffix.lower()
    records: list[tuple[int, Any, Any]] = []
    if suffix == ".csv":
        with path.open("r", encoding="utf-8-sig", newline="") as handle:
            sample = handle.read(4096)
            handle.seek(0)
            try:
                dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
            except csv.Error:
                dialect = csv.excel
            rows = list(csv.reader(handle, dialect))
        if len(rows) < header_row:
            raise ValueError(f"{path}: header row {header_row} does not exist")
        gl_col, amount_col = _find_header_columns(rows[header_row - 1], path)
        for row_number, row in enumerate(rows[header_row:], start=header_row + 1):
            if not row or not any(str(item).strip() for item in row):
                continue
            records.append((
                row_number,
                row[gl_col] if gl_col < len(row) else None,
                row[amount_col] if amount_col < len(row) else None,
            ))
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
            gl_col, amount_col = _find_header_columns(headers, path)
            for row_number, row in enumerate(
                worksheet.iter_rows(min_row=header_row + 1, values_only=True),
                start=header_row + 1,
            ):
                if not row or not any(value is not None for value in row):
                    continue
                records.append((
                    row_number,
                    row[gl_col] if gl_col < len(row) else None,
                    row[amount_col] if amount_col < len(row) else None,
                ))
        finally:
            workbook.close()
    else:
        raise ValueError(f"{path}: supported GL formats are .csv, .xlsx and .xlsm")

    result: list[GLRow] = []
    for row_number, gl_value, amount_value in records:
        if gl_value is None or str(gl_value).strip() == "":
            continue
        result.append(GLRow(
            gl=_gl_number(gl_value, context=f"{path}, row {row_number}"),
            amount=_decimal(amount_value, context=f"{path}, row {row_number}"),
            source_row=row_number,
        ))
    return result


def first_match_index(rows: Iterable[GLRow]) -> tuple[dict[int, Decimal], list[GLRow]]:
    """Match Excel XLOOKUP(..., match_mode=0, search_mode=1): first duplicate wins."""
    index: dict[int, Decimal] = {}
    duplicates: list[GLRow] = []
    for row in rows:
        if row.gl in index:
            duplicates.append(row)
        else:
            index[row.gl] = row.amount
    return index, duplicates


def _all_accounts(module: Any) -> list[GLAccount]:
    return [value for value in vars(module).values() if isinstance(value, GLAccount)]


def _account_codes(accounts: Iterable[GLAccount]) -> tuple[int, ...]:
    return tuple(code for account in accounts for code in account.codes)


def _path_from_data_root(data_root: Path, value: str | None) -> Path | None:
    if not value:
        return None
    path = Path(value)
    return path if path.is_absolute() else (data_root / path).resolve()


def _period_settings(
    key: str,
    raw: Mapping[str, Any],
    data_root: Path,
    usd_rates: Mapping[str, Decimal],
) -> PeriodSettings:
    label = str(raw.get("label", "")).strip()
    gl_file_value = raw.get("gl_file")
    if not label or not gl_file_value:
        raise ValueError(f"periods.{key} requires both 'label' and 'gl_file'")

    month_rate = get_month_rate(dict(usd_rates), label)
    opening_ytd_file = _path_from_data_root(data_root, raw.get("opening_ytd_file"))
    opening_ytd_usd_file = _path_from_data_root(
        data_root, raw.get("opening_ytd_usd_file")
    )
    opening_ytd_usd_sheet = raw.get("opening_ytd_usd_sheet")
    if opening_ytd_usd_file is None and opening_ytd_usd_sheet:
        opening_ytd_usd_file = opening_ytd_file or _path_from_data_root(
            data_root, str(gl_file_value)
        )

    return PeriodSettings(
        key=key,
        label=label,
        ytd_label=str(raw.get("ytd_label", f"YTD {label}")),
        gl_file=_path_from_data_root(data_root, str(gl_file_value)),  # type: ignore[arg-type]
        gl_sheet=raw.get("gl_sheet"),
        opening_ytd_file=opening_ytd_file,
        opening_ytd_sheet=raw.get("opening_ytd_sheet"),
        opening_ytd_usd_file=opening_ytd_usd_file,
        opening_ytd_usd_sheet=opening_ytd_usd_sheet,
        month_usd_rate=month_rate,
    )


def load_period(settings: PeriodSettings, header_row: int = 1) -> PeriodData:
    month_rows = read_gl_rows(
        settings.gl_file, sheet_name=settings.gl_sheet, header_row=header_row
    )
    month_index, month_duplicates = first_match_index(month_rows)

    opening_rows: list[GLRow] | None = None
    opening_index: dict[int, Decimal] | None = None
    opening_duplicates: list[GLRow] = []
    if settings.opening_ytd_file:
        opening_rows = read_gl_rows(
            settings.opening_ytd_file,
            sheet_name=settings.opening_ytd_sheet,
            header_row=header_row,
        )
        opening_index, opening_duplicates = first_match_index(opening_rows)

    opening_usd_rows: list[GLRow] | None = None
    opening_usd_index: dict[int, Decimal] | None = None
    opening_usd_duplicates: list[GLRow] = []
    if settings.opening_ytd_usd_file:
        if not settings.opening_ytd_usd_sheet:
            raise ValueError(
                f"Period '{settings.key}' must configure opening_ytd_usd_sheet. "
                "Previous YTD USD must be supplied explicitly; it cannot be "
                "reconstructed by dividing the previous YTD EGP by the current rate."
            )
        opening_usd_rows = read_gl_rows(
            settings.opening_ytd_usd_file,
            sheet_name=settings.opening_ytd_usd_sheet,
            header_row=header_row,
        )
        opening_usd_index, opening_usd_duplicates = first_match_index(opening_usd_rows)

    return PeriodData(
        settings=settings,
        month_rows=month_rows,
        month_index=month_index,
        month_duplicates=month_duplicates,
        opening_ytd_rows=opening_rows,
        opening_ytd_index=opening_index,
        opening_ytd_duplicates=opening_duplicates,
        opening_ytd_usd_rows=opening_usd_rows,
        opening_ytd_usd_index=opening_usd_index,
        opening_ytd_usd_duplicates=opening_usd_duplicates,
    )


def _sum_codes(index: Mapping[int, Decimal], codes: Iterable[int]) -> Decimal:
    # One GL can only be selected once. Missing GLs behave like Excel XLOOKUP's
    # if_not_found=0, and duplicate GL rows use the first source occurrence.
    return sum((index.get(code, ZERO) for code in set(codes)), ZERO)


def _all_code_set(accounts: Iterable[GLAccount]) -> set[int]:
    return {code for account in accounts for code in account.codes}


def build_eight_sheet_groups(config: Mapping[str, Any]) -> tuple[dict[int, tuple[int, ...]], dict[int, bool]]:
    """Build the report rows while validating the two fee buckets explicitly.

    The existing Python model contains FEES_YR_YQ as one combined group, while the
    Excel template has separate FEES (YR) and FEES (YQ) rows. The split is therefore
    an explicit configuration item, not a guessed accounting rule.
    """
    fee_split = config.get("eight_sheet", {}).get("fee_split", {})
    fee_year = tuple(int(x) for x in fee_split.get("yr_codes", []))
    fee_quarter = tuple(int(x) for x in fee_split.get("yq_codes", []))
    if not fee_year or not fee_quarter:
        raise ValueError(
            "data/reporting_config.json must define eight_sheet.fee_split.yr_codes "
            "and yq_codes. Python currently has one combined FEES_YR_YQ group, but "
            "the Excel template separates YR and YQ; the split must not be invented."
        )

    expected_fees = set(statement_models.FEES_YR_YQ.codes)
    if set(fee_year) & set(fee_quarter):
        raise ValueError("eight_sheet.fee_split: a GL code appears in both YR and YQ")
    if set(fee_year) | set(fee_quarter) != expected_fees:
        missing = sorted(expected_fees - (set(fee_year) | set(fee_quarter)))
        unexpected = sorted((set(fee_year) | set(fee_quarter)) - expected_fees)
        raise ValueError(
            "eight_sheet.fee_split must partition FEES_YR_YQ.codes exactly. "
            f"Missing: {missing}; unexpected: {unexpected}"
        )

    revenue_groups: dict[int, tuple[int, ...]] = {
        5: statement_models.REV_SCH_NON_SCH.codes,
        6: fee_year,
        7: fee_quarter,
        8: statement_models.ANCILLARY_REV.codes,
        9: statement_models.CHARTER.codes,
        10: statement_models.CARGO.codes,
        11: statement_models.KARNAK.codes,
        12: statement_models.OTHER_REV.codes,
    }
    all_revenue_codes = _all_code_set(_all_accounts(revenue_accounts))
    assigned_revenue: set[int] = set()
    for row, codes in revenue_groups.items():
        overlap = assigned_revenue.intersection(codes)
        if overlap:
            raise ValueError(f"Revenue report row {row} duplicates GL codes: {sorted(overlap)}")
        assigned_revenue.update(codes)
    revenue_groups[26] = tuple(sorted(all_revenue_codes - assigned_revenue))

    cost_groups: dict[int, tuple[int, ...]] = {
        row: _account_codes(accounts)
        for row, accounts in COGS_LINE_ACCOUNTS.items()
    }
    all_cost_codes = _all_code_set(_all_accounts(cost_accounts))
    assigned_cost: set[int] = set()
    for row, codes in cost_groups.items():
        overlap = assigned_cost.intersection(codes)
        if overlap:
            raise ValueError(f"COGS report row {row} duplicates GL codes: {sorted(overlap)}")
        assigned_cost.update(codes)
    cost_groups[27] = tuple(sorted(all_cost_codes - assigned_cost))

    groups = {**revenue_groups, **cost_groups}
    row_is_revenue = {row: True for row in revenue_groups}
    row_is_revenue.update({row: False for row in cost_groups})

    owners: dict[int, int] = {}
    for row, codes in groups.items():
        for code in codes:
            if code in owners:
                raise ValueError(f"GL {code} assigned to report rows {owners[code]} and {row}")
            owners[code] = row
    return groups, row_is_revenue


def _excel_value(value: Decimal) -> int | float:
    return int(value) if value == value.to_integral_value() else float(value)


def _write_cell(ws: Any, address: str, value: Any) -> None:
    cell = ws[address]
    if isinstance(cell.value, str) and cell.value.startswith("="):
        raise ValueError(f"Refusing to overwrite existing formula at {ws.title}!{address}")
    if isinstance(value, Decimal):
        value = _excel_value(value)
    cell.value = value


def _set_full_recalculation(workbook: Any) -> None:
    workbook.calculation.calcMode = "auto"
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True


def _write_two_sheet_report(
    template: Path,
    output: Path,
    period: PeriodData,
) -> None:
    workbook = load_workbook(template)
    if "Sheet1" not in workbook.sheetnames or "فعلى حالى" not in workbook.sheetnames:
        raise ValueError("Two-sheet template must contain 'Sheet1' and 'فعلى حالى'")

    mapping_ws = workbook["فعلى حالى"]
    if "Table1" not in mapping_ws.tables:
        raise ValueError("Worksheet 'فعلى حالى' is missing the expected Table1 table")
    table: Table = mapping_ws.tables["Table1"]

    # Write the raw SAP rows exactly as supplied. This preserves row order and
    # duplicate rows so Excel's XLOOKUP (first occurrence) remains the reference.
    old_end = int(table.ref.split(":")[1][1:])
    new_end = max(2, len(period.month_rows) + 1)
    for row_number in range(2, max(old_end, new_end) + 1):
        if row_number <= new_end:
            source = period.month_rows[row_number - 2]
            mapping_ws.cell(row_number, 8, source.gl)
            mapping_ws.cell(row_number, 9, _excel_value(source.amount))
        else:
            mapping_ws.cell(row_number, 8).value = None
            mapping_ws.cell(row_number, 9).value = None
    table.ref = f"H1:I{new_end}"
    if table.autoFilter is not None:
        table.autoFilter.ref = table.ref

    report_ws = workbook["Sheet1"]
    for row_number in (5, 28, 56, 85, 112, 135, 159):
        report_ws.cell(row_number, 2, period.settings.label)

    _set_full_recalculation(workbook)
    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output)
    workbook.close()


def _write_formula(ws: Any, address: str, formula: str) -> None:
    """Write a formula to the generated copy; template formulas remain untouched."""
    ws[address] = formula


def _populate_financial_mapping(
    ws: Any,
    periods: Mapping[str, PeriodData],
    groups: Mapping[int, tuple[int, ...]],
    row_is_revenue: Mapping[int, bool],
) -> None:
    # Monthly source columns in the template: Current=B/C, Budget=H/I, Compared=N/O.
    # Opening YTD balances are stored separately for each scenario. USD opening
    # balances are already translated YTD USD; never divide opening EGP by a rate.
    layout = {
        "current": {
            "month_egp": "B", "month_usd": "C",
            "opening_egp": "B", "opening_usd": "C",
            "ytd_egp": "E", "ytd_usd": "F",
            "rate_cell": "B2", "month_label": "B4", "ytd_label": "E4",
        },
        "budget": {
            "month_egp": "H", "month_usd": "I",
            "opening_egp": "E", "opening_usd": "F",
            "ytd_egp": "K", "ytd_usd": "L",
            "rate_cell": "H2", "month_label": "H4", "ytd_label": "K4",
        },
        "compared": {
            "month_egp": "N", "month_usd": "O",
            "opening_egp": "H", "opening_usd": "I",
            "ytd_egp": "Q", "ytd_usd": "R",
            "rate_cell": "N2", "month_label": "N4", "ytd_label": "Q4",
        },
    }

    for key, period in periods.items():
        cells = layout[key]
        if period.opening_ytd_index is None:
            raise ValueError(
                f"Period '{key}' ({period.settings.label}) is missing previous-month "
                "YTD EGP balances. Configure opening_ytd_file/opening_ytd_sheet."
            )
        if period.opening_ytd_usd_index is None:
            raise ValueError(
                f"Period '{key}' ({period.settings.label}) is missing previous-month "
                "YTD USD balances. Configure opening_ytd_usd_file and "
                "opening_ytd_usd_sheet. YTD USD must be accumulated from the prior "
                "month; an average/current-period rate is not a valid substitute."
            )

        _write_cell(ws, cells["rate_cell"], period.settings.month_usd_rate)
        _write_cell(ws, cells["month_label"], period.settings.label)
        _write_cell(ws, cells["ytd_label"], period.settings.ytd_label)

        for report_row, codes in groups.items():
            month_egp = _sum_codes(period.month_index, codes)
            if row_is_revenue[report_row]:
                month_egp *= Decimal("-1")
            _write_cell(ws, f'{cells["month_egp"]}{report_row}', month_egp)

            opening_egp = _sum_codes(period.opening_ytd_index, codes)
            opening_usd = _sum_codes(period.opening_ytd_usd_index, codes)
            opening_row = OPENING_YTD_ROWS[report_row]
            _write_cell(ws, f'{cells["opening_egp"]}{opening_row}', opening_egp)
            _write_cell(ws, f'{cells["opening_usd"]}{opening_row}', opening_usd)

            # Monthly USD uses the selected month's rate. YTD USD then adds
            # the current month USD to the prior month's cumulative USD.
            month_usd_formula = (
                f'={cells["month_egp"]}{report_row}/{cells["rate_cell"]}'
            )
            _write_formula(ws, f'{cells["month_usd"]}{report_row}', month_usd_formula)
            _write_formula(
                ws, f'{cells["ytd_egp"]}{report_row}',
                f'={cells["month_egp"]}{report_row}+{cells["opening_egp"]}{opening_row}',
            )
            _write_formula(
                ws, f'{cells["ytd_usd"]}{report_row}',
                f'={cells["month_usd"]}{report_row}+{cells["opening_usd"]}{opening_row}',
            )

    # The template's YTD rate cells are for displaying an effective cumulative
    # rate in the fuel variance analysis only; they are not used to calculate YTD USD.
    _write_formula(ws, "E2", "=IFERROR(E14/F14,0)")
    _write_formula(ws, "K2", "=IFERROR(K14/L14,0)")
    _write_formula(ws, "Q2", "=IFERROR(Q14/R14,0)")

    _write_cell(ws, "B33", periods["current"].settings.ytd_label)
    _write_cell(ws, "E33", periods["budget"].settings.ytd_label)
    _write_cell(ws, "H33", periods["compared"].settings.ytd_label)


def _load_kpi_table(path: Path, sheet_name: str | None = None) -> dict[str, dict[str, Any]]:
    if not path.is_file():
        raise FileNotFoundError(f"KPI input not found: {path}")
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet_name:
            if sheet_name not in workbook.sheetnames:
                raise ValueError(f"{path}: KPI worksheet {sheet_name!r} not found")
            ws = workbook[sheet_name]
        else:
            ws = workbook.active
        headers = [_norm(cell.value) for cell in ws[1]]
        if "metric" not in headers and "kpi" not in headers:
            raise ValueError(
                f"{path}: KPI input must have a 'Metric' or 'KPI' column "
                "and period/scope columns."
            )
        metric_col = headers.index("metric") if "metric" in headers else headers.index("kpi")
        result: dict[str, dict[str, Any]] = {}
        for values in ws.iter_rows(min_row=2, values_only=True):
            if not values or metric_col >= len(values) or not values[metric_col]:
                continue
            metric_key = _norm(values[metric_col])
            result[metric_key] = {
                headers[i]: values[i] for i in range(min(len(headers), len(values)))
                if i != metric_col
            }
        return result
    finally:
        workbook.close()


def _kpi_value(
    rows: Mapping[str, Mapping[str, Any]],
    aliases: Sequence[str],
    column: str,
    *,
    required: bool = True,
) -> Any:
    row = None
    for alias in aliases:
        row = rows.get(_norm(alias))
        if row is not None:
            break
    if row is None:
        if required:
            raise ValueError(f"KPIs.xlsx is missing metric row: {aliases[0]}")
        return None

    for header in (column, _norm(column)):
        if header in row:
            value = row[header]
            if value is not None and str(value).strip() != "":
                return value
    if required:
        raise ValueError(f"KPIs.xlsx: metric {aliases[0]!r} is missing column {column!r}")
    return None


def _populate_block_hours(
    workbook: Any,
    kpi_rows: Mapping[str, Mapping[str, Any]],
) -> None:
    ws = workbook["BlockHours"]
    aliases = {
        "aircraft_count": ("AC No.", "Aircraft Count"),
        "block_hours": ("Block Hours",),
        "cycles": ("No. Of Cycles", "Cycles"),
        "pax_count": ("PAX Count", "Passenger Count"),
        "load_factor": ("LF % (RPK/ASK)", "Load Factor"),
        "ask_mil": ("ASK (Mil)", "ASK"),
        "rpk_mil": ("RPK (Mil)", "RPK"),
        "utilization": ("Utilization (BH)", "Utilization"),
    }
    kpi_columns = {
        "compared": {"month": "comparedmonth", "ytd": "comparedytd"},
        "current": {"month": "currentmonth", "ytd": "currentytd"},
        "budget": {"month": "budgetmonth", "ytd": "budgetytd"},
    }
    for metric, row_pair in KPI_TEMPLATE_CELLS.items():
        excel_row = row_pair[0]
        for period_key, scopes in kpi_columns.items():
            for scope, column in scopes.items():
                value = _kpi_value(
                    kpi_rows, aliases[metric], column, required=True
                )
                target_col = BLOCK_HOUR_COLS[period_key][scope]
                _write_cell(ws, f"{target_col}{excel_row}", _decimal(
                    value, context=f"KPIs.{aliases[metric][0]}.{column}"
                ))


def _load_fuel_input(
    path: Path,
    *,
    sheet_name: str | None = None,
) -> dict[str, Decimal]:
    """Read fuel barrel quantities as a two-row table: Scope, Barrels.

    Accepted forms:
      Scope | Barrels       (Month, YTD)
      Metric | Month | YTD  (a row named Barrels / Barrels Consumed)
    """
    if not path.is_file():
        raise FileNotFoundError(f"Fuel input not found: {path}")
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet_name:
            if sheet_name not in workbook.sheetnames:
                raise ValueError(f"{path}: fuel worksheet {sheet_name!r} not found")
            ws = workbook[sheet_name]
        else:
            ws = workbook.active
        headers = [_norm(cell.value) for cell in ws[1]]
        values: dict[str, Decimal] = {}

        if "scope" in headers and ("barrels" in headers or "amount" in headers or "value" in headers):
            scope_col = headers.index("scope")
            value_col = next(headers.index(x) for x in ("barrels", "amount", "value") if x in headers)
            for row in ws.iter_rows(min_row=2, values_only=True):
                scope = _norm(row[scope_col] if scope_col < len(row) else None)
                if scope in {"month", "monthly"}:
                    values["month"] = _decimal(row[value_col], context=f"{path} Month barrels")
                elif scope in {"ytd", "yeartodate", "cumulative"}:
                    values["ytd"] = _decimal(row[value_col], context=f"{path} YTD barrels")
        elif "metric" in headers and "month" in headers and "ytd" in headers:
            metric_col, month_col, ytd_col = headers.index("metric"), headers.index("month"), headers.index("ytd")
            for row in ws.iter_rows(min_row=2, values_only=True):
                metric = _norm(row[metric_col] if metric_col < len(row) else None)
                if metric in {"barrels", "barrelsconsumed", "fuelbarrels", "quantity"}:
                    values["month"] = _decimal(row[month_col], context=f"{path} Month barrels")
                    values["ytd"] = _decimal(row[ytd_col], context=f"{path} YTD barrels")
                    break
        else:
            raise ValueError(
                f"{path}: expected Scope|Barrels rows (Month and YTD), or "
                "Metric|Month|YTD with a Barrels row."
            )

        missing = {"month", "ytd"} - set(values)
        if missing:
            raise ValueError(f"{path}: missing fuel barrel scopes: {sorted(missing)}")
        return values
    finally:
        workbook.close()


def _populate_fuel(
    workbook: Any,
    fuel_by_period: Mapping[str, Mapping[str, Decimal]],
) -> None:
    for sheet_name in ("Fuel EGP", "Fuel USD"):
        ws = workbook[sheet_name]
        for period_key, scopes in fuel_by_period.items():
            for scope in ("month", "ytd"):
                column = FUEL_COLS[period_key][scope]
                _write_cell(ws, f"{column}6", scopes[scope])


def _period_cost(
    period: PeriodData,
    codes: Iterable[int],
    *,
    opening: bool = False,
) -> Decimal:
    index = period.opening_ytd_index if opening else period.month_index
    if index is None:
        raise ValueError(f"Period {period.settings.key} is missing opening YTD data")
    return _sum_codes(index, codes)


def _populate_expenses_and_wages(
    workbook: Any,
    periods: Mapping[str, PeriodData],
) -> None:
    # The Expenses sheet links directly to the YTD USD cells in
    # FinancialStatementDetailMapping. Do not overwrite those template formulas.
    wage_ws = workbook["Wages"]
    wage_groups = {
        5: _account_codes((cost_categories.CAT_CASH_WAGES,)),
        6: _account_codes((cost_categories.CAT_IN_KIND_BENEFITS,)),
        7: _account_codes((cost_categories.CAT_SOCIAL_INSURANCE,)),
    }

    for period_key, period in periods.items():
        if period.opening_ytd_index is None or period.opening_ytd_usd_index is None:
            raise ValueError(
                f"Period '{period_key}' requires previous-month YTD EGP and USD inputs."
            )
        month_wage_col = WAGE_MONTH_COLS[period_key]
        ytd_wage_col = WAGE_YTD_COLS[period_key]

        for row, codes in wage_groups.items():
            month_egp = _sum_codes(period.month_index, codes)
            opening_egp = _sum_codes(period.opening_ytd_index, codes)
            opening_usd = _sum_codes(period.opening_ytd_usd_index, codes)
            month_usd = monthly_usd(month_egp, period.settings.month_usd_rate)

            # Keep the input EGP rows for the template's monthly conversion formulas.
            _write_cell(wage_ws, f"{month_wage_col}{row}", month_egp)
            _write_cell(wage_ws, f"{ytd_wage_col}{row}", opening_egp + month_egp)

            # YTD USD is accumulated, not recalculated at an average rate.
            ytd_usd = cumulative_ytd_usd(
                opening_usd, month_egp, period.settings.month_usd_rate
            )
            _write_cell(wage_ws, f"{ytd_wage_col}{row + 9}", ytd_usd)


def _update_eight_sheet_labels(workbook: Any, periods: Mapping[str, PeriodData]) -> None:
    current = periods["current"].settings
    compared = periods["compared"].settings
    budget = periods["budget"].settings

    block = workbook["BlockHours"]
    for address, label in {
        "B2": compared.label, "C2": current.label, "E2": f"{budget.label}\n(budget)",
        "I2": compared.ytd_label, "J2": current.ytd_label, "L2": f"{budget.ytd_label}\n(budget)",
    }.items():
        _write_cell(block, address, label)

    mapping = workbook["FinancialStatementDetailMapping"]
    # Set the period captions and FX cells. Formula cells are deliberately not changed.
    for address, value in {
        "B2": current.month_usd_rate,
        "H2": budget.month_usd_rate,
        "N2": compared.month_usd_rate,
    }.items():
        _write_cell(mapping, address, value)

    sheet_headers = {
        "FinancialStatementDetails": {"B1": compared.label, "C1": current.label, "E1": f"{budget.label} Budget",
                                      "I1": compared.ytd_label, "J1": current.ytd_label, "L1": f"{budget.ytd_label} Budget"},
        "Revenue": {"B1": compared.label, "C1": current.label, "E1": f"{budget.label} Budget",
                    "I1": compared.ytd_label, "J1": current.ytd_label, "L1": f"{budget.ytd_label} Budget"},
        "Fuel EGP": {"B3": compared.label, "C3": current.label, "E3": f"{budget.label} (Budget)",
                     "I3": compared.ytd_label, "J3": current.ytd_label, "L3": f"{budget.ytd_label} (Budget)"},
        "Fuel USD": {"B3": compared.label, "C3": current.label, "E3": f"{budget.label} (Budget)",
                     "I3": compared.ytd_label, "J3": current.ytd_label, "L3": f"{budget.ytd_label} (Budget)"},
        "Expenses": {"B3": f"{budget.label} (Budget)", "D3": current.label, "E3": compared.label,
                     "L3": f"{budget.ytd_label} (Budget)", "N3": current.ytd_label, "O3": compared.ytd_label},
        "Wages": {"B3": f"{budget.label} (Budget)", "D3": current.label, "E3": compared.label,
                  "L3": f"{budget.ytd_label} (Budget)", "N3": current.ytd_label, "O3": compared.ytd_label,
                  "B13": f"{budget.label} (Budget)", "D13": current.label, "E13": compared.label,
                  "L13": f"{budget.ytd_label} (Budget)", "N13": current.ytd_label, "O13": compared.ytd_label},
    }
    for sheet_name, values in sheet_headers.items():
        ws = workbook[sheet_name]
        for address, value in values.items():
            _write_cell(ws, address, value)


def generate_eight_sheet(
    template: Path,
    output: Path,
    periods: Mapping[str, PeriodData],
    kpi_rows: Mapping[str, Mapping[str, Any]],
    fuel_by_period: Mapping[str, Mapping[str, Decimal]],
    config: Mapping[str, Any],
) -> None:
    workbook = load_workbook(template)
    required_sheets = {
        "FinancialStatementDetailMapping", "BlockHours", "FinancialStatementDetails",
        "Revenue", "Fuel EGP", "Fuel USD", "Expenses", "Wages",
    }
    missing = required_sheets - set(workbook.sheetnames)
    if missing:
        raise ValueError(f"Eight-sheet template is missing sheets: {sorted(missing)}")

    groups, row_is_revenue = build_eight_sheet_groups(config)
    mapping_ws = workbook["FinancialStatementDetailMapping"]
    _populate_financial_mapping(mapping_ws, periods, groups, row_is_revenue)
    _populate_block_hours(workbook, kpi_rows)
    _populate_fuel(workbook, fuel_by_period)
    _populate_expenses_and_wages(workbook, periods)
    _update_eight_sheet_labels(workbook, periods)

    _set_full_recalculation(workbook)
    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output)
    workbook.close()


def _reconciliation_report(
    period: PeriodData,
    known_codes: set[int],
    output_dir: Path,
) -> dict[str, Any]:
    month_unmapped = sorted(set(period.month_index) - known_codes)
    opening_unmapped = sorted(set(period.opening_ytd_index or {}) - known_codes)
    opening_usd_unmapped = sorted(set(period.opening_ytd_usd_index or {}) - known_codes)
    summary = {
        "period": period.settings.key,
        "label": period.settings.label,
        "month_usd_rate": str(period.settings.month_usd_rate),
        "month_rows": len(period.month_rows),
        "month_unique_gls": len(period.month_index),
        "month_duplicate_rows": len(period.month_duplicates),
        "month_unmapped_gls": month_unmapped,
        "opening_ytd_egp_rows": len(period.opening_ytd_rows or []),
        "opening_ytd_egp_duplicate_rows": len(period.opening_ytd_duplicates),
        "opening_ytd_egp_unmapped_gls": opening_unmapped,
        "opening_ytd_usd_rows": len(period.opening_ytd_usd_rows or []),
        "opening_ytd_usd_duplicate_rows": len(period.opening_ytd_usd_duplicates),
        "opening_ytd_usd_unmapped_gls": opening_usd_unmapped,
        "ytd_usd_method": "previous_month_ytd_usd + current_month_egp / current_month_rate",
        "duplicate_policy": "first source occurrence wins (Excel XLOOKUP search_mode=1)",
        "unmapped_policy": "unmapped GLs are reported; they are not silently deleted from SAP input",
    }

    output_dir.mkdir(parents=True, exist_ok=True)
    details_path = output_dir / f"reconciliation_{period.settings.key}.csv"
    with details_path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(["Scope", "Source Row", "GL", "Amount", "Status"])
        for scope, rows, unmapped, duplicates in (
            ("Month", period.month_rows, set(month_unmapped), period.month_duplicates),
            ("Opening YTD EGP", period.opening_ytd_rows or [], set(opening_unmapped), period.opening_ytd_duplicates),
            ("Opening YTD USD", period.opening_ytd_usd_rows or [], set(opening_usd_unmapped), period.opening_ytd_usd_duplicates),
        ):
            for row in rows:
                status = "UNMAPPED" if row.gl in unmapped else (
                    "DUPLICATE_AFTER_FIRST" if row in duplicates else "MAPPED"
                )
                if status != "MAPPED":
                    writer.writerow([scope, row.source_row, row.gl, str(row.amount), status])
    summary["detail_csv"] = str(details_path)
    (output_dir / f"reconciliation_{period.settings.key}.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    return summary


def run(config_path: Path) -> list[Path]:
    config_path = config_path.resolve()
    config = json.loads(config_path.read_text(encoding="utf-8"))
    project_root = Path(__file__).resolve().parents[1]
    data_root = (project_root / "data").resolve()
    system_dir = (data_root / "system_data").resolve()
    template_dir = (data_root / "templates").resolve()
    output_dir = (data_root / "output").resolve()

    rate_settings = config.get("inputs", {}).get("usd_rates", {})
    rate_file = _path_from_data_root(
        data_root, rate_settings.get("file", "system_data/usd_rates.xlsx")
    )
    if not rate_file:
        raise ValueError("Configure inputs.usd_rates.file in data/reporting_config.json")
    usd_rates = load_usd_rates(
        rate_file,
        sheet_name=rate_settings.get("sheet"),
        header_row=int(rate_settings.get("header_row", 1)),
    )

    raw_periods = config.get("periods", {})
    period_settings = {
        key: _period_settings(key, raw_periods[key], data_root, usd_rates)
        for key in PERIOD_KEYS
    }
    header_row = int(config.get("input", {}).get("header_row", 1))
    periods = {
        key: load_period(settings, header_row=header_row)
        for key, settings in period_settings.items()
    }

    # YTD USD must be supplied as the previous month's cumulative USD balance.
    missing_opening = [
        key for key, period in periods.items()
        if period.opening_ytd_index is None or period.opening_ytd_usd_index is None
    ]
    if missing_opening:
        raise ValueError(
            "The eight-sheet report requires previous-month YTD balances in both EGP "
            "and USD for each scenario. Configure opening_ytd_file/opening_ytd_sheet "
            "and opening_ytd_usd_file/opening_ytd_usd_sheet for: "
            f"{', '.join(missing_opening)}. Previous YTD USD must not be derived "
            "by applying a current-month or average rate to YTD EGP."
        )

    kpi_settings = config.get("inputs", {}).get("kpis", {})
    kpi_file = _path_from_data_root(data_root, kpi_settings.get("file", "system_data/KPIs.xlsx"))
    kpi_rows = _load_kpi_table(kpi_file, kpi_settings.get("sheet"))

    fuel_settings = config.get("inputs", {}).get("fuel", {})
    fuel_by_period: dict[str, dict[str, Decimal]] = {}
    fuel_files = {
        "current": fuel_settings.get("current_file", "system_data/fuel_current.xlsx"),
        "compared": fuel_settings.get("compared_file", "system_data/fuel_compared.xlsx"),
    }
    for key in ("current", "compared"):
        fuel_path = _path_from_data_root(data_root, fuel_files[key])
        fuel_by_period[key] = _load_fuel_input(
            fuel_path, sheet_name=fuel_settings.get(f"{key}_sheet")
        )

    # Budget barrels are read from the Budget Month/YTD columns of a 'Fuel Barrels'
    # metric in KPIs.xlsx. This keeps the required system_data folder to the six
    # user-specified input sets and avoids inventing a fuel-budget file.
    budget_fuel_month = _kpi_value(
        kpi_rows, ("Fuel Barrels", "Fuel Barrels Consumed"),
        "budgetmonth", required=True,
    )
    budget_fuel_ytd = _kpi_value(
        kpi_rows, ("Fuel Barrels", "Fuel Barrels Consumed"),
        "budgetytd", required=True,
    )
    fuel_by_period["budget"] = {
        "month": _decimal(budget_fuel_month, context="KPIs Fuel Barrels budgetmonth"),
        "ytd": _decimal(budget_fuel_ytd, context="KPIs Fuel Barrels budgetytd"),
    }

    known_codes = (
        _all_code_set(_all_accounts(cost_accounts))
        | _all_code_set(_all_accounts(revenue_accounts))
    )
    reconciliation = {
        key: _reconciliation_report(period, known_codes, output_dir)
        for key, period in periods.items()
    }

    templates = config.get("templates", {})
    two_template = _path_from_data_root(
        data_root, templates.get("two_sheet", "templates/financial analysis mapping.xlsx")
    )
    eight_template = _path_from_data_root(
        data_root, templates.get("eight_sheet", "templates/ppt slides prepair.xlsx")
    )
    if not two_template or not two_template.is_file():
        raise FileNotFoundError(f"Two-sheet template not found: {two_template}")
    if not eight_template or not eight_template.is_file():
        raise FileNotFoundError(f"Eight-sheet template not found: {eight_template}")

    outputs: list[Path] = []
    for key in PERIOD_KEYS:
        output = output_dir / f"financial_analysis_mapping_{key}.xlsx"
        _write_two_sheet_report(two_template, output, periods[key])
        outputs.append(output)

    eight_output = output_dir / config.get(
        "outputs", {}
    ).get("eight_sheet", "financial_kpi_report.xlsx")
    if not eight_output.is_absolute():
        eight_output = output_dir / eight_output
    generate_eight_sheet(
        eight_template, eight_output, periods, kpi_rows, fuel_by_period, config
    )
    outputs.append(eight_output)

    summary = {
        "generated_files": [str(path) for path in outputs],
        "periods": {
            key: {
                "label": periods[key].settings.label,
                "month_usd_rate": str(periods[key].settings.month_usd_rate),
                "ytd_usd_method": (
                    "previous_month_ytd_usd + current_month_usd"
                ),
                "previous_ytd_usd_source": str(
                    periods[key].settings.opening_ytd_usd_file
                ),
                "previous_ytd_usd_sheet": periods[key].settings.opening_ytd_usd_sheet,
            }
            for key in PERIOD_KEYS
        },
        "comparison_is_user_selected": True,
        "reconciliation": reconciliation,
        "formula_recalculation": "Excel full recalculation is requested on open.",
        "equivalence_status": "Not certified until populated reference-period outputs are compared field by field.",
    }
    output_dir.mkdir(parents=True, exist_ok=True)
    (output_dir / "run_summary.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    return outputs


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Generate two-sheet GL mapping files and the eight-sheet KPI workbook."
    )
    parser.add_argument(
        "--config", type=Path, default=Path("data/reporting_config.json"),
        help="Three-period configuration file (default: data/reporting_config.json).",
    )
    parser.add_argument("--verbose", action="store_true")
    args = parser.parse_args()
    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.INFO,
        format="%(levelname)s %(message)s",
    )
    for generated in run(args.config):
        print(f"Generated: {generated}")


if __name__ == "__main__":
    main()
