from accounting_engine.get_gl_account_balance import get_gl_account_balance
from accounting_models.models import GLAccount, GLAccountBalance
from accounting_engine.system_reader import load_gl_excel
import accounting_models.gl_rev_accounts as rev
import accounting_models.gl_cost_accounts as cost


def financial_analysis_calculator(system_data) -> list[GLAccountBalance]:
        raw_data = load_gl_excel(system_data)
        account_balance = []

        for name, value in vars(cost).items():
            if isinstance(value, GLAccount):
                balance = get_gl_account_balance(
                    value,
                    raw_data,
                )
                account_balance.append(balance)

        for name, value in vars(rev).items():
            if isinstance(value, GLAccount):
                balance = get_gl_account_balance(
                    value,
                    raw_data,
                )
                account_balance.append(balance)
        return account_balance
