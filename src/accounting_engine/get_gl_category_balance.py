from decimal import Decimal
import pandas as pd
from accounting_engine.get_gl_account_balance import get_gl_account_balance
from accounting_models.models import Category, CategoryBalance


def get_gl_category_balance(
    category: Category,
    gl_df: pd.DataFrame,
) -> CategoryBalance:
    account_balances = tuple(
        get_gl_account_balance(account, gl_df)
        for account in category.gl_accounts
    )

    total_balance = sum(
        (account.balance for account in account_balances),
        Decimal("0"),
    )

    return CategoryBalance(
        id=category.id,
        label_en=category.label_en,
        label_ar=category.label_ar,
        total_balance=total_balance,
        accounts=account_balances,
    )
