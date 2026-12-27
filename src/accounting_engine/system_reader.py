import pandas as pd
from decimal import Decimal


def load_gl_excel(file_path: str) -> pd.DataFrame:
    # Load only necessary columns
    df = pd.read_excel(file_path, usecols=["gl_code", "amount"])

    # Ensure gl_code is int
    df["gl_code"] = df["gl_code"].astype(int)

    # Convert amount to Decimal to preserve precision
    df["amount"] = df["amount"].apply(lambda x: Decimal(str(x)))

    # Optional: Set pandas display to show decimals nicely
    pd.set_option("display.float_format", lambda x: f"{Decimal(x):,.5f}")
    df.loc[
        df["gl_code"].astype(str).str.startswith("4"),
        "amount"
    ] *= Decimal("-1")

    return df

def load_gl_account(file_path: str) -> pd.DataFrame:

    df = pd.read_excel(
        file_path,
        header=4  # row 5 contains headers
    )

    # Clean column names
    df.columns = df.columns.str.strip()

    # Keep only the columns you need
    df = df[['G/L acct', 'Balance']]

    # Remove rows where G/L acct is empty
    df = df.dropna(subset=['G/L acct'])
    df['G/L acct'] = (
        df['G/L acct']
        .astype('Int64')
        .astype(str)
    )
    df = df.rename(columns={
        'G/L acct': 'gl_code',
        'Balance': 'balance'
    })
    print(df.head())

    return df
