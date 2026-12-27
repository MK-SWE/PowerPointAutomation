from decimal import Decimal

from accounting_engine.financial_statement_calculator import financial_statement_calculator
from accounting_engine.gl_balance_excel_replacer import replace_gl_ids_with_balances_for_financial_analysis_sheet
from accounting_engine.financial_analysis_calculator import financial_analysis_calculator
from pathlib import Path

from data_builder import build_flat_data
from json_loader import load_json
from ppt_engine.ppt_engine import render_ppt


def ppt_replace():

    # get project root (PowerPointAutomation/)
    base_dir = Path(__file__).resolve().parent.parent

    # correct absolute-safe paths
    data_path = base_dir / "data" / "processed" / "final.json"
    template_path = base_dir / "data" / "templates" / "template.pptx"
    output_path = base_dir / "data" / "output" / "report.pptx"
    raw = load_json(data_path)
    data = build_flat_data(raw)

    print(data)  # debug

    render_ppt(
        template_path,
        data,
        output_path
    )

def financial_analysis(base_dir, excel_path_src, excel_path_dist):
    actual_accounts_balance = financial_analysis_calculator(system_data=base_dir / "data" / "system_data" / "gl-actual.xlsx")
    budget_accounts_balance = financial_analysis_calculator(system_data=base_dir / "data" / "system_data" / "gl-budget.xlsx")
    compared_accounts_balance = financial_analysis_calculator(system_data=base_dir / "data" / "system_data" / "gl-compared.xlsx")

    replace_gl_ids_with_balances_for_financial_analysis_sheet(
        excel_path=f"{excel_path_src}",
        output_path=f"{excel_path_dist}",
        period="actual",
        gl_accounts=actual_accounts_balance,
        work_sheet="financial-analysis",
    )
    # replace_gl_ids_with_balances_for_period(
    #     excel_path=f"{excel_path_dist}",
    #     output_path=f"{excel_path_dist}",
    #     period="budget",
    #     gl_accounts=budget_accounts_balance,
    #     work_sheet = "financial_analysis",
    # )
    # replace_gl_ids_with_balances_for_financial_analysis_sheet(
    #     excel_path=f"{excel_path_dist}",
    #     output_path=f"{excel_path_dist}",
    #     period="compared",
    #     gl_accounts=compared_accounts_balance,
    #     work_sheet="financial-analysis",
    # )
    
def financial_statement(base_dir, excel_path_src, excel_path_dist):
    # current_period_usd_rate= Decimal(input("What is the current period USD rate?: ")) TODO: reEnable this
    # compared_period_usd_rate = Decimal(input("What is the compared period USD rate?: ")) TODO: reEnable this
    current_period_usd_rate = Decimal(1)
    compared_period_usd_rate = Decimal(1)

    actual_accounts_balance = financial_statement_calculator(
        system_data=base_dir / "data" / "system_data" / "gl-actual.xlsx",
        usd_rate=current_period_usd_rate,)
    compared_accounts_balance = financial_statement_calculator(
        system_data=base_dir / "data" / "system_data" / "gl-compared.xlsx",
        usd_rate=compared_period_usd_rate,)

    replace_gl_ids_with_balances_for_financial_analysis_sheet(
        excel_path=f"{excel_path_dist}",
        output_path=f"{excel_path_dist}",
        period="actual",
        gl_accounts=actual_accounts_balance,
        work_sheet="FinancialStatementDetailMapping",
    )
    replace_gl_ids_with_balances_for_financial_analysis_sheet(
        excel_path=f"{excel_path_dist}",
        output_path=f"{excel_path_dist}",
        period="compared",
        gl_accounts=compared_accounts_balance,
        work_sheet="FinancialStatementDetailMapping",
    )

def main():
    base_dir = Path(__file__).resolve().parent.parent
    # excel_path_src = base_dir / "data" / "templates" / "financial-analysis-template.xlsx"
    excel_path_src = base_dir / "data" / "templates" / "test-template.xlsx"
    excel_path_dist = base_dir / "data" / "output" / "financial-analysis.xlsx"
    
    # financial_analysis(base_dir, excel_path_src, excel_path_dist)
    financial_statement(base_dir, excel_path_src, excel_path_dist)


if __name__ == "__main__":
    main()
