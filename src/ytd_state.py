"""Carry forward YTD report-line balances between monthly report runs.

The source of truth is the previous report's FinancialStatementDetailMapping sheet.
The app also writes a JSON sidecar for each scenario/month so subsequent runs do not
depend on Excel formula caches being recalculated by desktop Excel.

First-run/bootstrap support:
  * read a previous generated eight-sheet workbook; or
  * read a manual Opening YTD worksheet with columns:
      Scenario | Report Line | YTD EGP | YTD USD

Report Line is the mapping-sheet row number (5..27, excluding subtotal rows).
"""
from __future__ import annotations

import json
import re
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Mapping

from openpyxl import load_workbook


SCENARIOS = ("current", "compared", "budget")
REPORT_LINE_ROWS = (
    5, 6, 7, 8, 9, 10, 11, 12,
    14, 15, 16, 17, 18, 19, 20, 21, 22, 23,
    26, 27,
)

# YTD result columns in FinancialStatementDetailMapping.
# These reflect the original 8-sheet template layout.
YTD_COLUMNS = {
    "current": ("E", "F"),
    "budget": ("K", "L"),
    "compared": ("Q", "R"),
}


@dataclass(frozen=True)
class YTDBalances:
    scenario: str
    month_key: str
    egp: dict[int, Decimal]
    usd: dict[int, Decimal]


def _normalise(value: Any) -> str:
    return re.sub(r"[^a-z0-9]", "", str(value or "").strip().lower())


def month_key(value: Any, context: str = "period") -> str:
    if isinstance(value, datetime):
        return value.strftime("%Y-%m")
    if isinstance(value, date):
        return value.strftime("%Y-%m")
    raw = str(value or "").strip()
    if not raw:
        raise ValueError(f"{context}: month label is blank")
    formats = (
        "%b%y", "%b-%y", "%b %y", "%B%y", "%B-%y", "%B %y",
        "%b%Y", "%b-%Y", "%b %Y", "%B%Y", "%B-%Y", "%B %Y",
        "%Y-%m", "%Y/%m", "%m/%Y", "%m-%Y",
    )
    for fmt in formats:
        try:
            return datetime.strptime(raw, fmt).strftime("%Y-%m")
        except ValueError:
            continue
    raise ValueError(
        f"{context}: unsupported month {value!r}; use a date or a label like 'Nov 2026'"
    )


def previous_month_key(value: Any) -> str:
    parsed = datetime.strptime(month_key(value), "%Y-%m")
    if parsed.month == 1:
        return f"{parsed.year - 1:04d}-12"
    return f"{parsed.year:04d}-{parsed.month - 1:02d}"


def _decimal(value: Any, context: str) -> Decimal:
    if value is None or str(value).strip() == "":
        raise ValueError(f"{context}: missing balance")
    try:
        result = Decimal(str(value).replace(",", "").strip())
    except InvalidOperation as exc:
        raise ValueError(f"{context}: invalid balance {value!r}") from exc
    if not result.is_finite():
        raise ValueError(f"{context}: balance must be finite, got {value!r}")
    return result


def _validate_scenario(scenario: str) -> str:
    key = _normalise(scenario)
    if key not in SCENARIOS:
        raise ValueError(f"scenario must be one of {SCENARIOS}, got {scenario!r}")
    return key


def history_state_path(history_dir: Path, scenario: str, period: Any) -> Path:
    scenario_key = _validate_scenario(scenario)
    return history_dir / f"ytd_state_{scenario_key}_{month_key(period)}.json"


def load_ytd_state_json(path: Path, scenario: str, expected_month: Any) -> YTDBalances:
    if not path.is_file():
        raise FileNotFoundError(path)
    payload = json.loads(path.read_text(encoding="utf-8"))
    scenario_key = _validate_scenario(scenario)
    payload_scenario = _validate_scenario(payload.get("scenario", ""))
    target_month = month_key(expected_month)
    payload_month = month_key(payload.get("month"), "state file month")
    if payload_scenario != scenario_key or payload_month != target_month:
        raise ValueError(
            f"{path}: state is for {payload_scenario}/{payload_month}, "
            f"but {scenario_key}/{target_month} was requested"
        )
    egp_raw = payload.get("ytd_egp", {})
    usd_raw = payload.get("ytd_usd", {})
    missing = [str(row) for row in REPORT_LINE_ROWS if str(row) not in egp_raw or str(row) not in usd_raw]
    if missing:
        raise ValueError(f"{path}: missing YTD balances for report rows {', '.join(missing)}")
    return YTDBalances(
        scenario=scenario_key,
        month_key=target_month,
        egp={row: _decimal(egp_raw[str(row)], f"{path}: row {row} YTD EGP") for row in REPORT_LINE_ROWS},
        usd={row: _decimal(usd_raw[str(row)], f"{path}: row {row} YTD USD") for row in REPORT_LINE_ROWS},
    )


def save_ytd_state_json(
    path: Path,
    scenario: str,
    period: Any,
    egp: Mapping[int, Decimal],
    usd: Mapping[int, Decimal],
) -> None:
    scenario_key = _validate_scenario(scenario)
    target_month = month_key(period)
    missing = [row for row in REPORT_LINE_ROWS if row not in egp or row not in usd]
    if missing:
        raise ValueError(f"cannot save YTD state; missing report rows: {missing}")
    payload = {
        "schema_version": 1,
        "scenario": scenario_key,
        "month": target_month,
        "ytd_egp": {str(row): str(egp[row]) for row in REPORT_LINE_ROWS},
        "ytd_usd": {str(row): str(usd[row]) for row in REPORT_LINE_ROWS},
        "calculation": "previous_month_ytd_usd + current_month_egp / current_month_usd_rate",
    }
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def read_mapping_sheet_ytd(
    workbook_path: Path,
    scenario: str,
    month: Any,
    *,
    sheet_name: str = "FinancialStatementDetailMapping",
) -> YTDBalances:
    """Bootstrap from a prior generated Excel workbook (must contain calculated values)."""
    if not workbook_path.is_file():
        raise FileNotFoundError(f"Previous report workbook not found: {workbook_path}")
    scenario_key = _validate_scenario(scenario)
    egp_col, usd_col = YTD_COLUMNS[scenario_key]

    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    try:
        if sheet_name not in workbook.sheetnames:
            raise ValueError(
                f"{workbook_path}: worksheet {sheet_name!r} is missing; "
                f"available: {workbook.sheetnames}"
            )
        ws = workbook[sheet_name]
        egp: dict[int, Decimal] = {}
        usd: dict[int, Decimal] = {}
        for row in REPORT_LINE_ROWS:
            egp_value = ws[f"{egp_col}{row}"].value
            usd_value = ws[f"{usd_col}{row}"].value
            egp[row] = _decimal(egp_value, f"{workbook_path}!{sheet_name}!{egp_col}{row}")
            usd[row] = _decimal(usd_value, f"{workbook_path}!{sheet_name}!{usd_col}{row}")
        return YTDBalances(
            scenario=scenario_key,
            month_key=month_key(month),
            egp=egp,
            usd=usd,
        )
    finally:
        workbook.close()


def read_manual_opening_ytd(
    workbook_path: Path,
    scenario: str,
    month: Any,
    *,
    sheet_name: str = "Opening YTD",
) -> YTDBalances:
    """Read a flat manual opening sheet with Scenario/Report Line/YTD EGP/YTD USD."""
    if not workbook_path.is_file():
        raise FileNotFoundError(f"Manual opening YTD workbook not found: {workbook_path}")
    scenario_key = _validate_scenario(scenario)
    target_month = month_key(month)

    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    try:
        if sheet_name not in workbook.sheetnames:
            raise ValueError(f"{workbook_path}: worksheet {sheet_name!r} not found")
        ws = workbook[sheet_name]
        headers = [_normalise(cell.value) for cell in ws[1]]

        def column(*names: str) -> int:
            aliases = {_normalise(name) for name in names}
            matches = [idx for idx, value in enumerate(headers) if value in aliases]
            if not matches:
                raise ValueError(
                    f"{workbook_path}!{sheet_name}: missing one of columns {names}"
                )
            return matches[0]

        scenario_col = column("Scenario")
        line_col = column("Report Line", "Line", "Row")
        egp_col = column("YTD EGP", "EGP YTD")
        usd_col = column("YTD USD", "USD YTD")
        month_col = next(
            (idx for idx, value in enumerate(headers) if value in {"month", "period"}),
            None,
        )

        egp: dict[int, Decimal] = {}
        usd: dict[int, Decimal] = {}
        for row_number, values in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            if not values or not any(value is not None for value in values):
                continue
            row_scenario = _validate_scenario(values[scenario_col])
            if row_scenario != scenario_key:
                continue
            if month_col is not None and month_key(values[month_col], f"row {row_number}") != target_month:
                continue
            line_value = values[line_col]
            try:
                line = int(line_value)
            except (TypeError, ValueError) as exc:
                raise ValueError(
                    f"{workbook_path}!{sheet_name}, row {row_number}: "
                    f"Report Line must be a mapping worksheet row number, got {line_value!r}"
                ) from exc
            if line not in REPORT_LINE_ROWS:
                raise ValueError(
                    f"{workbook_path}!{sheet_name}, row {row_number}: "
                    f"unknown report line {line}; expected one of {REPORT_LINE_ROWS}"
                )
            if line in egp:
                raise ValueError(
                    f"{workbook_path}!{sheet_name}: duplicate {scenario_key} entry for row {line}"
                )
            egp[line] = _decimal(values[egp_col], f"row {row_number} YTD EGP")
            usd[line] = _decimal(values[usd_col], f"row {row_number} YTD USD")

        missing = [row for row in REPORT_LINE_ROWS if row not in egp or row not in usd]
        if missing:
            raise ValueError(
                f"{workbook_path}!{sheet_name}: missing {scenario_key} YTD balances "
                f"for report rows {missing}"
            )
        return YTDBalances(scenario_key, target_month, egp, usd)
    finally:
        workbook.close()


def resolve_opening_ytd(
    scenario: str,
    selected_month: Any,
    *,
    history_dir: Path,
    previous_output_workbook: Path | None = None,
    manual_workbook: Path | None = None,
    manual_sheet: str = "Opening YTD",
    mapping_sheet: str = "FinancialStatementDetailMapping",
) -> YTDBalances:
    """Resolve the prior month state: app history, previous workbook, then manual sheet.

    The current/compared/budget scenario is resolved independently. A comparison
    period can therefore be any month, provided its own previous-month YTD state
    exists or is supplied through the bootstrap workbook.
    """
    scenario_key = _validate_scenario(scenario)
    prior_month = previous_month_key(selected_month)
    state_path = history_state_path(history_dir, scenario_key, prior_month)

    if state_path.is_file():
        return load_ytd_state_json(state_path, scenario_key, prior_month)

    if previous_output_workbook is not None:
        try:
            return read_mapping_sheet_ytd(
                previous_output_workbook,
                scenario_key,
                prior_month,
                sheet_name=mapping_sheet,
            )
        except (ValueError, FileNotFoundError):
            # Continue to the manual fallback, but surface the error if no fallback exists.
            if manual_workbook is None or not manual_workbook.is_file():
                raise

    if manual_workbook is not None:
        return read_manual_opening_ytd(
            manual_workbook,
            scenario_key,
            prior_month,
            sheet_name=manual_sheet,
        )

    raise FileNotFoundError(
        f"No previous YTD state was found for {scenario_key} {prior_month}. "
        f"Expected {state_path}, a previous generated workbook, or a manual "
        "Opening YTD workbook in data/system_data. Do not assume zero or derive "
        "previous YTD USD using an exchange rate."
    )
