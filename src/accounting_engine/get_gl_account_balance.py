import pandas as pd
from decimal import Decimal
from accounting_models.models import GLAccount, GLAccountBalance

def get_gl_account_balance(
    account: GLAccount,
    gl_df: pd.DataFrame,
) -> GLAccountBalance:
    matching_rows = gl_df[gl_df["gl_code"].isin(account.codes)]
    balance = round(Decimal(str(matching_rows["amount"].sum())),0)

    return GLAccountBalance(
        id=account.id,
        label_en=account.label_en,
        label_ar=account.label_ar,
        balance= balance
    )
