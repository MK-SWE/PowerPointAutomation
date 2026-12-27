from accounting_models.models import Category
import accounting_models.gl_cost_accounts as gla

CAT_FUEL_AND_OILS = Category(
    id="cat_fuel_and_oils",
    label_en="Fuel and Oils",
    label_ar="وقود وزيوت",
    gl_accounts=(
        gla.GL_AIR_FUEL,
        gla.GL_CAR_FUEL,
    ),
)

CAT_SPARE_PARTS_MATERIALS_AND_SUPPLIES = Category(
    id="cat_spare_parts_materials_and_supplies",
    label_en="Spare Parts, Materials and Supplies",
    label_ar="قطع غيار و مواد  ومهمات",
    gl_accounts=(
        gla.GL_CAR_SPARE_PARTS_AND_VEHICLE_MAINTENANCE_MATERIALS,
        gla.GL_SPARE_PARTS_AND_MAINTENANCE_MATERIALS_FOR_MACHINERY_AND_EQUIPMENT,
        gla.GL_ELECTRICAL_TOOLS_AND_SUPPLIES,
        gla.GL_MISCELLANEOUS_MATERIALS_AND_SUPPLIES,
        gla.GL_CLEANING_TOOLS_AND_SUPPLIES,
        gla.GL_UNIFORMS_FOR_EMPLOYEES,
    ),
)

CAT_ELECTRICITY_AND_WATER = Category(
    id="cat_electricity_and_water",
    label_en="Electricity and Water",
    label_ar="كهرباء ومياه",
    gl_accounts=(
        gla.GL_WATER_EXPENSES,
        gla.GL_ELECTRICITY_EXPENSES,
    ),
)

CAT_STATIONERY = Category(
    id="cat_stationery",
    label_en="Stationery",
    label_ar="ادوات كتابية",
    gl_accounts=(gla.GL_STATIONERY_AND_OFFICE_SUPPLIES,),
)

CAT_CASH_WAGES = Category(
    id="cat_cash_wages",
    label_en="Cash Wages",
    label_ar="اجور نقدية",
    gl_accounts=(
        gla.GL_PERMANENT_EMPLOYEES,
        gla.GL_SALARIES_LOCAL_AND_JAPANESE_HOSPITALITY,
        gla.GL_SEASONAL_WORKERS_WAGES,
        gla.GL_DIFFERENCE_BETWEEN_SALARY_AND_PENSION,
        gla.GL_BONUSES,
        gla.GL_SALARIES_AND_ALLOWANCES,
        gla.GL_CASH_BENEFITS,
    ),
)

CAT_IN_KIND_BENEFITS = Category(
    id="cat_in-kind_benefits",
    label_en="In-Kind Benefits",
    label_ar="مزايا عينية",
    gl_accounts=(
        gla.GL_FOOD_FOR_EMPLOYEES,
        gla.GL_MEDICAL_CARE_FOR_EMPLOYEES,
        gla.GL_TRANSPORTATION_FOR_EMPLOYEES,
        gla.GL_CULTURAL_AND_SOCIAL_SERVICES,
        gla.GL_OTHER_IN_KIND_BENEFITS_HOUSING_80_PERCENT,
    ),
)

CAT_SOCIAL_INSURANCE = Category(
    id="cat_social_insurance",
    label_en="Social Insurance",
    label_ar=" التامينات الاجتماعيه",
    gl_accounts=(
        gla.GL_SOCIAL_INSURANCE_FOR_EMPLOYEES,
        gla.GL_PRIVATE_INSURANCE_FUND_AND_PILOTS_SUPPORT,
        gla.GL_SOCIAL_INSURANCE_FOR_EMPLOYEES_ABROAD,
    ),
)

CAT_MAINTENANCE_EXPENSES = Category(
    id="cat_maintenance_expenses",
    label_en="Maintenance Expenses",
    label_ar="مصروفات صيانة",
    gl_accounts=(
        gla.GL_BUILDING_AND_CONSTRUCTION_MAINTENANCE,
        gla.GL_MACHINERY_AND_EQUIPMENT_MAINTENANCE,
        gla.GL_VEHICLE_MAINTENANCE,
        gla.GL_AIRCRAFT_MAINTENANCE_AND_OVERHAUL,
        gla.GL_OFFICE_FURNITURE_AND_EQUIPMENT_MAINTENANCE,
    ),
)

CAT_ADVERTISING_PUBLICITY_PRINTING_PUBLIC_RELATIONS_AND_RECEPTION_EXPENSES = Category(
    id="cat_advertising_publicity_printing_public_relations_and_reception_expenses",
    label_en="Advertising, Publicity, Printing, Public Relations and Reception Expenses",
    label_ar="مصروفات دعاية واعلان ونشر وطبع وعلاقات عامة واستقبال",
    gl_accounts=(
        gla.GL_ADVERTISING_AND_PUBLICITY,
        gla.GL_SALES_PROMOTION,
        gla.GL_PRINTING_AND_EXPENSES,
        gla.GL_PUBLIC_RELATIONS_AND_RECEPTION,
    ),
)

CAT_TRANSPORTATION_TRAVEL_AND_COMMUNICATION_EXPENSES = Category(
    id="cat_transportation_travel_and_communication_expenses",
    label_en="Transportation, Travel and Communication Expenses",
    label_ar="مصروفات نقل وانتقالات واتصالات",
    gl_accounts=(
        gla.GL_TRAVEL_AND_TRANSPORTATION_ALLOWANCE,
        gla.GL_FIXED_TRANSPORTATION_ALLOWANCE,
        gla.GL_TELEPHONES,
        gla.GL_TELEGRAPHS_SITA,
        gla.GL_MAIL,
    ),
)

CAT_RENT_OF_FIXED_ASSETS_EXCLUDING_REAL_ESTATE = Category(
    id="cat_rent_of_fixed_assets_excluding_real_estate",
    label_en="Rent of Fixed Assets (Excluding Real Estate)",
    label_ar="ايجار اصول ثابتة ( بخلاف العقارات)",
    gl_accounts=(
        gla.GL_RENTAL_OF_MACHINERY_AND_EQUIPMENT,
        gla.GL_AIRCRAFT_RENTAL,
        gla.GL_RENTAL_OF_TRANSPORTATION_VEHICLES,
        gla.GL_RENTAL_OF_SOFTWARE_AND_SYSTEMS,
    ),
)

CAT_OTHER_SERVICE_EXPENSES = Category(
    id="cat_other_service_expenses",
    label_en="Other Service Expenses",
    label_ar="مصروفات خدمية اخرى",
    gl_accounts=(
        gla.GL_SUBSCRIPTIONS_TO_LOCAL_AUTHORITIES,
        gla.GL_SUBSCRIPTIONS_TO_INTERNATIONAL_ORGANIZATIONS,
        gla.GL_INSURANCE_EXPENSES,
        gla.GL_TRAINING_PROGRAM_COSTS,
    ),
)

CAT_OPERATING_EXPENSES = Category(
    id="cat_operating_expenses",
    label_en="Operating Expenses",
    label_ar="مصروفات تشغيل",
    gl_accounts=(
        gla.GL_EXECUTIVE_AUTHORITY_EXPENSES,
        gla.GL_LANDING_AND_ACCOMMODATION_FEES,
        gla.GL_RECEPTION_AND_TRANSFER_EXPENSES,
        gla.GL_PASSENGER_LODGING,
        gla.GL_TRANSIT_OVERFLIGHT_FEES,
        gla.GL_SERVICES_PROVIDED_ON_AIRCRAFT,
    ),
)

CAT_SERVICE_RELATED_EXPENSES = Category(
    id="cat_service-related_expenses",
    label_en="Service-Related Expenses",
    label_ar="نفقات خدميه",
    gl_accounts=(
        gla.GL_BONUSES_FOR_NON_EMPLOYEES,
        gla.GL_TAXES_AND_FEES_PAID_TO_FOREIGN_GOVERNMENTS,
        gla.GL_BANK_COMMISSIONS_AND_EXPENSES,
        gla.GL_LEGAL_EXPENSES,
        gla.GL_PENSION_RELATED_MEDICAL_CARE,
        gla.GL_MISCELLANEOUS_SERVICE_EXPENSES,
    ),
)

CAT_DEPRECIATION_OF_FIXED_ASSETS = Category(
    id="cat_depreciation_of_fixed_assets",
    label_en="Depreciation of Fixed Assets",
    label_ar="اهلاك الاصول الثابتة",
    gl_accounts=(
        gla.GL_DEPRECIATION_OF_BUILDINGS_AND_CONSTRUCTION,
        gla.GL_DEPRECIATION_OF_MACHINERY_AND_EQUIPMENT,
        gla.GL_DEPRECIATION_OF_TRANSPORTATION_VEHICLES_ENGINES_AND_CIRCULATING_UNITS,
        gla.GL_DEPRECIATION_OF_TOOLS_AND_INSTRUMENTS,
        gla.GL_DEPRECIATION_OF_OFFICE_FURNITURE_AND_EQUIPMENT,
    ),
)

CAT_AMORTIZATION_OF_INTANGIBLE_ASSETS_AND_CAPITALIZED_EXPENSES = Category(
    id="cat_amortization_of_intangible_assets_and_capitalized_expenses",
    label_en="Amortization of Intangible Assets and Capitalized Expenses",
    label_ar="استهلاك الاصول غير الملموسة والنفقات المرسملة",
    gl_accounts=(gla.GL_DEPRECIATION_OF_INTANGIBLE_ASSETS_AND_CAPITALIZED_EXPENSES,),
)

CAT_INTEREST_EXPENSES = Category(
    id="cat_interest_expenses",
    label_en="Interest Expenses",
    label_ar="فوائد مدينة",
    gl_accounts=(gla.GL_INTEREST_PAYABLE,),
)

CAT_RENT_OF_REAL_ESTATE_LAND_AND_BUILDINGS = Category(
    id="cat_rent_of_real_estate_land_and_buildings",
    label_en="Rent of Real Estate (Land and Buildings)",
    label_ar="ايجار عقارات (اراضى و مبانى)",
    gl_accounts=(gla.GL_RENT_OF_REAL_ESTATE_LAND_AND_BUILDINGS,),
)

CAT_PROPERTY_TAXES = Category(
    id="cat_property_taxes",
    label_en="Property Taxes",
    label_ar="ضرائب عقارية",
    gl_accounts=(gla.GL_PROPERTY_TAXES,),
)

CAT_INDIRECT_TAXES_ON_OPERATIONS = Category(
    id="cat_indirect_taxes_on_operations",
    label_en="Indirect Taxes on Operations",
    label_ar="ضرائب غير مباشرة على النشاط",
    gl_accounts=(
        gla.GL_DOMESTIC_TAXES_AND_STAMPS,
        gla.GL_HEALTH_INSURANCE_CONTRIBUTIONS,
        gla.GL_CIVIL_AVIATION_SUPPORT_AND_DEVELOPMENT_FUND,
    ),
)

CAT_TOTAL_BURDENS_AND_LOSSES = Category(
    id="cat_total_burdens_and_losses",
    label_en="Total Burdens and Losses",
    label_ar=" جملة الاعباء والخسائر",
    gl_accounts=(
        gla.GL_ACCRUED_BURDENS_AND_LOSSES,
        gla.GL_PROVISIONS_OTHER_THAN_DEPRECIATION,
        gla.GL_BAD_DEBTS,
        gla.GL_COMPENSATION_AND_FINES,
        gla.GL_DONATIONS_AND_AID,
        gla.GL_FOREIGN_EXCHANGE_LOSSES,
        gla.GL_PRIOR_YEARS_EXPENSES,
        gla.GL_CAPITAL_LOSSES,
        gla.GL_EXTRAORDINARY_LOSSES,
        gla.GL_INCOME_TAXES,
    ),
)