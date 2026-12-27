from collections import defaultdict
from accounting_models.models import Category

# raw_rows: list of objects with .gl_code and .amount


def aggregate_gl_to_category(raw_rows, categories: tuple[Category, ...]):
    """
    Returns nested dictionary:
    { category_id: { 'total': <category_total>, 'accounts': {gl_account_id: total} } }
    """
    # Build GL code → GLAccount → Category mapping
    code_to_account = {}
    account_to_category = {}

    for cat in categories:
        for acc in cat.gl_accounts:
            account_to_category[acc.id] = cat.id
            for code in acc.codes:
                code_to_account[code] = acc

    # Prepare nested totals dict
    result = defaultdict(lambda: {"total": 0.0, "accounts": defaultdict(float)})

    # Process rows
    for row in raw_rows:
        acc = code_to_account.get(row.gl_code)
        if not acc:
            continue  # Unknown GL code, skip

        cat_id = account_to_category[acc.id]
        result[cat_id]["total"] += row.amount
        result[cat_id]["accounts"][acc.id] += row.amount

    return result
