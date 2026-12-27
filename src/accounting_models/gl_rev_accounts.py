from accounting_models.models import GLAccount

GL_SOLD_SERVICES = GLAccount(
    id="sold_services",
    label_en="Sold services",
    label_ar="خدمات مباعه",
    codes=(
        4100000000,
        4142110000,
        4142110002,
        4142111000,
        4142111200,
        4142112000,
        4142120000,
        4142120002,
        4142121000,
        4142130000,
        4142130002,
        4142140000,
        4142150000,
        4142160000,
        4142170000,
        4142170002,
        4142180000,
        4142180002,
        4142190000,
        4142191000,
        4142200000,
        4142210000,
        4142230000,
        4142310000,
        4142310002,
        4142330000,
        4142400000,
        4142410000,
        4142420000,
        4142500000,
        4142510000,
        4142520000,
        4142521000,
        4142522000,
        4142523000,
        4142530000,
        4142540000,
        4142550000,
        4142560000,
        4142820000,
        4142830000,
        4142840000,
        4142850000,
        4142860000,
        4147000000,
        4147120000,
        4147200000,
        4147210000,
        4147300000,
        4147310000,
        4147320000,
        4147330000,
        4150000000,
        4171310000,
        4171320000,
        4171320001,
        4171330000,
        4171340000,
        4171350000,
        4171360000,
        4171370000,
        4171380000,
        4171390000,
        4171410000,
        4171420000,
        4171432000,
        4172000000,
        4173000000,
        4177000000,
        4177100000,
        4177200000,
        4177300000,
        4177400000,
        4177500000,
        4177510000,
        4177600000,
        4177610000,
        4177620000,
        4177700000,
        4177710000,
        4177710001,
        4177710002,
        4177710003,
        4177720000,
        4177730000,
        4177740000,
        4177750000,
        4177780000,
        4177800000,
        4177900000,
        4178000000,
        4177710004,
    ),
)

GL_REVENUE_FROM_LEASING_SPACES_AIR_CARGO_COMPANY = GLAccount(
    id="revenue_from_leasing_spaces_air_cargo_company",
    label_en="Revenue from leasing spaces to the air cargo company (Protocol)",
    label_ar="إيراد تأجير فراغات لشركه الشحن الجوى (بروتكول)",
    codes=(
        4142750000,
        4142751000,
        4142752000,
    ),
)

GL_REVENUE_FROM_FUEL_PRICE_INCREASES = GLAccount(
    id="revenue_from_fuel_price_increases",
    label_en="Revenue from fuel price increases (YR)",
    label_ar="إيراد مقابل أرتفاع أسعار وقود (YR)",
    codes=(
        4142890000,
        4142900000,
    ),
)

GL_INSURANCE_REVENUE = GLAccount(
    id="insurance_revenue",
    label_en="Insurance revenue",
    label_ar="أيراد تأمين",
    codes=(
        4143600000,
        4143620000,
        4143610000,
    ),
)

GL_REVENUE_FROM_AIRCRAFT_AND_ENGINE_RENTALS = GLAccount(
    id="revenue_from_aircraft_and_engine_rentals",
    label_en="Revenue from aircraft and engine rentals",
    label_ar="إيراد إيجار طائرات و محركات",
    codes=(
        4142710000,
        4172720000,
    ),
)

GL_GRANTS_AND_SUBSIDIES = GLAccount(
    id="grants_and_subsidies",
    label_en="Grants and subsidies",
    label_ar="منح وإعانات",
    codes=(4200000000,),
)

GL_INTEREST_RECEIVABLE = GLAccount(
    id="interest_receivable",
    label_en="Interest receivable",
    label_ar="فوائد دائنه",
    codes=(
        4300000000,
        4331000000,
        4351000000,
        4352000000,
        4354000000,
    ),
)

GL_REVERSED_PROVISIONS = GLAccount(
    id="reversed_provisions",
    label_en="Reversed provisions",
    label_ar="مخصصات انتفى الغرض منها",
    codes=(
        4410000000,
        4420000000,
    ),
)

GL_MISCELLANEOUS_REVENUES_AND_PROFITS = GLAccount(
    id="miscellaneous_revenues_and_profits",
    label_en="Miscellaneous revenues and profits",
    label_ar="ايرادات وارباح متنوعة",
    codes=(
        4400000000,
        4442000000,
        4443000000,
        4447700000,
        4447710000,
        4447720000,
        4447760000,
        4447770000,
        4447780000,
        4448100000,
        4491000000,
    ),
)

GL_COMPENSATION_AND_FINES_INCOME = GLAccount(
    id="compensation_and_fines_income",
    label_en="Compensation and fines",
    label_ar="تعويضات و غرامات",
    codes=(4441000000,),
)

GL_RECEIVABLE_RENTS = GLAccount(
    id="receivable_rents",
    label_en="Receivable rents",
    label_ar="إيجارات دائنه",
    codes=(
        4445000000,
        4445100000,
        4445110000,
    ),
)

GL_EARNED_DISCOUNTS = GLAccount(
    id="earned_discounts",
    label_en="Earned discounts",
    label_ar="خصم مكتسب",
    codes=(4446000000,),
)

GL_FOREIGN_EXCHANGE_GAINS = GLAccount(
    id="foreign_exchange_gains",
    label_en="Foreign exchange gains",
    label_ar="ارباح فروق عملة",
    codes=(
        4450000000,
        4451000000,
        4452000000,
    ),
)

GL_PRIOR_YEARS_REVENUES = GLAccount(
    id="prior_years_revenues",
    label_en="Prior years revenues",
    label_ar="أيرادات سنوات سابقه",
    codes=(
        4460000000,
        4462000000,
    ),
)

GL_CAPITAL_GAINS = GLAccount(
    id="capital_gains",
    label_en="Capital gains",
    label_ar="أرباح رأسماليه",
    codes=(4470000000,),
)

GL_EXTRAORDINARY_REVENUES_AND_PROFITS = GLAccount(
    id="extraordinary_revenues_and_profits",
    label_en="Extraordinary revenues and profits",
    label_ar="إيرادات وارباح غير عادية",
    codes=(
        4480000000,
        4481000000,
    ),
)
