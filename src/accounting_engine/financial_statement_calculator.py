from decimal import Decimal

from accounting_engine.get_gl_account_balance import get_gl_account_balance
from accounting_models.models import GLAccount, GLAccountBalance
from accounting_engine.system_reader import load_gl_excel
import accounting_models.financial_statement_models as rev_41


def financial_statement_calculator(system_data, usd_rate: Decimal) -> list[GLAccountBalance]:
        raw_data = load_gl_excel(system_data)
        account_balance = []

        for name, value in vars(rev_41).items():
            if isinstance(value, GLAccount):
                egp_balance = get_gl_account_balance(
                    value,
                    raw_data,
                )
                balance: GLAccountBalance = GLAccountBalance(
                    egp_balance.id,
                    egp_balance.label_en,
                    egp_balance.label_ar,
                    egp_balance.balance / usd_rate,
                )

                account_balance.append(balance)
        return account_balance
