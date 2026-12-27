from decimal import Decimal, InvalidOperation

def to_decimal(value):
    try:
        return Decimal(str(value))
    except (InvalidOperation, ValueError):
        return None


def format_egp(value):
    """
    EGP: no decimals + thousand separators
    """
    if value is None:
        return ""

    try:
        return f"{int(Decimal(value)):,}"
    except:
        return str(value)
        raise


def format_usd(value):
    """
    USD: 2 decimals + thousand separators
    """
    if value is None:
        return ""

    try:
        return f"{Decimal(value):,.0f}"
    except:
        return str(value)
        raise

def clean_numeric(value):
    """
    Convert formatted strings (with commas) back to float for charts.
    """
    if value is None:
        return 0.0
    if isinstance(value, (int, float, Decimal)):
        return float(value)
    
    try:
        # Remove commas and convert
        clean_val = str(value).replace(",", "")
        return float(clean_val)
    except:
        return 0.0