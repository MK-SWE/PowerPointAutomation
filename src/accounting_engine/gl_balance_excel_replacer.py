from typing import Literal

from openpyxl import load_workbook

from accounting_models.models import GLAccountBalance


def replace_gl_ids_with_balances_for_financial_analysis_sheet(
    excel_path: str,
    output_path: str,
    period: Literal["budget", "actual", "compared"],
    gl_accounts: list[GLAccountBalance],
    work_sheet: str,
) -> None:

    balances_by_id = {
        f"{account.id}-{period}": account.balance
        for account in gl_accounts
    }

    wb = load_workbook(excel_path)

    # if "financial-analysis" not in wb.sheetnames:
    #     raise ValueError("Worksheet 'financial-analysis' not found")
    if work_sheet not in wb.sheetnames:
        raise ValueError(f"Worksheet '{work_sheet}' not found")

    # ws = wb["financial-analysis"]
    ws = wb[work_sheet]

    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue

            cell_value = str(cell.value).strip()

            # Handle multiple IDs separated by newlines
            if "\n" in cell_value:
                ids = [item.strip() for item in cell_value.splitlines() if item.strip()]

                total = 0.0

                for gl_id in ids:
                    if gl_id in balances_by_id:
                        total += float(balances_by_id[gl_id])
                    else:
                        print("Not found:", repr(gl_id))
                cell.value = total

            # Handle single ID
            elif cell_value in balances_by_id:
                cell.value = float(balances_by_id[cell_value])

            elif cell_value.endswith(f"-{period}"):
                print("Not found:", repr(cell_value))

    wb.save(output_path)
