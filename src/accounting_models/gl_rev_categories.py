from accounting_models.models import Category
import accounting_models.gl_rev_accounts as gla

CAT_TOTAL_REVENUE_FROM_CURRENT_OPERATIONS = Category(
    id="cat_total_revenue_from_current_operations",
    label_en="Total Revenue from Current Operations",
    label_ar="جملة ايرادات النشاط الجارى",
    gl_accounts=(
        gla.GL_SOLD_SERVICES,
        gla.GL_REVENUE_FROM_LEASING_SPACES_AIR_CARGO_COMPANY,
        gla.GL_REVENUE_FROM_FUEL_PRICE_INCREASES,
        gla.GL_INSURANCE_REVENUE,
        gla.GL_REVENUE_FROM_AIRCRAFT_AND_ENGINE_RENTALS,
    ),
)

CAT_GRANTS_AND_SUBSIDIES = Category(
    id="cat_grants_and_subsidies",
    label_en="Grants and Subsidies",
    label_ar="منح واعانات",
    gl_accounts=(gla.GL_GRANTS_AND_SUBSIDIES,),
)

CAT_TOTAL_INCOME_FROM_INVESTMENTS_AND_INTEREST = Category(
    id="cat_total_income_from_investments_and_interest",
    label_en="Total Income from Investments and Interest",
    label_ar="جملة ايرادات استثمارات وفوائد",
    gl_accounts=(gla.GL_INTEREST_RECEIVABLE,),
)

CAT_TOTAL_OTHER_INCOME_AND_PROFITS = Category(
    id="cat_total_other_income_and_profits",
    label_en="Total Other Income and Profits",
    label_ar="جملة ايرادات وارباح اخرى",
    gl_accounts=(
        gla.GL_REVERSED_PROVISIONS,
        gla.GL_MISCELLANEOUS_REVENUES_AND_PROFITS,
        gla.GL_COMPENSATION_AND_FINES_INCOME,
        gla.GL_RECEIVABLE_RENTS,
        gla.GL_EARNED_DISCOUNTS,
        gla.GL_FOREIGN_EXCHANGE_GAINS,
        gla.GL_PRIOR_YEARS_REVENUES,
        gla.GL_CAPITAL_GAINS,
        gla.GL_EXTRAORDINARY_REVENUES_AND_PROFITS,
    ),
)
