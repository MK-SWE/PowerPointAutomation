from accounting_models.models import Category

def print_category_report(nested_totals, categories: tuple[Category, ...]):
    for cat in categories:
        cat_data = nested_totals.get(cat.id)
        if not cat_data:
            continue

        print(f"Category: {cat.label_en} (Total: {cat_data['total']:,.0f})")

        for acc in cat.gl_accounts:
            acc_total = cat_data["accounts"].get(acc.id, 0)
            print(f"  GL Account: {acc.label_en} → {acc_total:,.0f}")

        print("-" * 40)