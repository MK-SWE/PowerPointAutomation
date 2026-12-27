from accounting_models.models import GLAccount

GL_AIR_FUEL = GLAccount(
    id="air_plan_fuel",
    label_en="Air Plan Fuel",
    label_ar="وقود طائرات",
    codes=(
        3100000000,
        3121100000,
        3121200000,
        3121300000,
    ),
)

GL_CAR_FUEL = GLAccount(
    id="car_fuel",
    label_en="Car Fuel",
    label_ar="وقود سيارات",
    codes=(
        3122000000,
        3124100000,
        3153000000,
    ),
)

GL_CAR_SPARE_PARTS_AND_VEHICLE_MAINTENANCE_MATERIALS = GLAccount(
    id="car_spare_parts_and_vehicle_maintenance_materials",
    label_en="Car spare parts and vehicle maintenance materials",
    label_ar="قطع غيار و مواد صيانه سيارات",
    codes=(3131200000,),
)

GL_SPARE_PARTS_AND_MAINTENANCE_MATERIALS_FOR_MACHINERY_AND_EQUIPMENT = GLAccount(
    id="spare_parts_and_maintenance_materials_for_machinery_and_equipment",
    label_en="Spare parts and maintenance materials for machinery and equipment",
    label_ar="قطع غيار و مواد صيانه الات ومعدات",
    codes=(
        3131300000,
        3131400000,
    ),
)

GL_ELECTRICAL_TOOLS_AND_SUPPLIES = GLAccount(
    id="electrical_tools_and_supplies",
    label_en="Electrical tools and supplies",
    label_ar="ادوات كهربائيه",
    codes=(3132100000,),
)

GL_MISCELLANEOUS_MATERIALS_AND_SUPPLIES = GLAccount(
    id="miscellaneous_materials_and_supplies",
    label_en="Miscellaneous materials and supplies",
    label_ar="مواد و مهمات متنوعه",
    codes=(
        3132200000,
        3132500000,
        3132510000,
        3141000000,
    ),
)

GL_CLEANING_TOOLS_AND_SUPPLIES = GLAccount(
    id="cleaning_tools_and_supplies",
    label_en="Cleaning tools and supplies",
    label_ar="ادوات نظافه",
    codes=(3132300000,),
)

GL_UNIFORMS_FOR_EMPLOYEES = GLAccount(
    id="uniforms_for_employees",
    label_en="Uniforms for employees",
    label_ar="ملابس عاملين",
    codes=(3132400000,),
)

GL_WATER_EXPENSES = GLAccount(
    id="water_expenses",
    label_en="Water Expenses",
    label_ar="مصروف مياه",
    codes=(3151000000,),
)

GL_ELECTRICITY_EXPENSES = GLAccount(
    id="electricity_expenses",
    label_en="Electricity Expenses",
    label_ar="مصروف كهرباء",
    codes=(3152000000,),
)

GL_STATIONERY_AND_OFFICE_SUPPLIES = GLAccount(
    id="stationery_and_office_supplies",
    label_en="Stationery and office supplies",
    label_ar="ادوات كتابيه",
    codes=(
        3161000000,
        3162000000,
        3162100000,
        3163000000,
    ),
)

GL_PERMANENT_EMPLOYEES = GLAccount(
    id="permanent_employees",
    label_en="Permanent employees",
    label_ar="الوظائف الدائمه",
    codes=(
        3200000000,
        3211100000,
        3211200000,
        3211300000,
        3211400000,
        3211500000,
        3211600000,
        3211700000,
    ),
)

GL_SALARIES_LOCAL_AND_JAPANESE_HOSPITALITY = GLAccount(
    id="salaries_local_and_japanese_hospitality_staff",
    label_en="Salaries of local employees and Japanese hospitality staff",
    label_ar="مرتبات محليين و الضيافه اليابانيه",
    codes=(
        3212100000,
        3212300000,
        3212310000,
    ),
)

GL_SEASONAL_WORKERS_WAGES = GLAccount(
    id="seasonal_workers_wages_comprehensive_bonus",
    label_en="Seasonal workers wages & comprehensive bonus",
    label_ar="اجور موسمين و مكافأه شامله",
    codes=(
        3212400000,
        3212500000,
    ),
)

GL_DIFFERENCE_BETWEEN_SALARY_AND_PENSION = GLAccount(
    id="difference_between_salary_and_pension",
    label_en="Difference between salary and pension",
    label_ar="الفرق بين المرتب و المعاش",
    codes=(3213100000,),
)

GL_BONUSES = GLAccount(
    id="bonuses",
    label_en="Bonuses",
    label_ar="المكافأت",
    codes=(
        3215110000,
        3215300000,
        3215310000,
        3215380000,
        3215380001,
        3215380003,
        3215380004,
        3215411000,
        3215493200,
        3215500000,
        3215510000,
        3215600000,
        3215730000,
        3215740000,
    ),
)

GL_SALARIES_AND_ALLOWANCES = GLAccount(
    id="salaries_and_allowances",
    label_en="Salaries and allowances",
    label_ar="رواتب و بدلات",
    codes=(
        3216100000,
        3216210000,
        3216220000,
        3216340000,
        3216360000,
        3216410000,
        3216420000,
        3216530000,
        3216540000,
        3216560000,
        3216610000,
        3216620000,
        3216630000,
        3216640000,
        3216730000,
    ),
)

GL_CASH_BENEFITS = GLAccount(
    id="cash_benefits",
    label_en="Cash benefits",
    label_ar="مزايا نقديه",
    codes=(
        3217100000,
        3217500000,
        3217620000,
        3217630000,
        3217640000,
        3217650000,
        3217660000,
    ),
)

GL_FOOD_FOR_EMPLOYEES = GLAccount(
    id="food_for_employees",
    label_en="Food for employees",
    label_ar="اغذية للعاملين",
    codes=(3221000000,),
)

GL_MEDICAL_CARE_FOR_EMPLOYEES = GLAccount(
    id="medical_care_for_employees",
    label_en="Medical care for employees",
    label_ar="علاج عاملين",
    codes=(3224000000,),
)

GL_TRANSPORTATION_FOR_EMPLOYEES = GLAccount(
    id="transportation_for_employees",
    label_en="Transportation for employees",
    label_ar="نقل للعاملين",
    codes=(3223000000,),
)

GL_CULTURAL_AND_SOCIAL_SERVICES = GLAccount(
    id="cultural_and_social_services",
    label_en="Cultural and social services",
    label_ar="خدمات ثقافية واجتماعية",
    codes=(3225000000,),
)

GL_OTHER_IN_KIND_BENEFITS_HOUSING_80_PERCENT = GLAccount(
    id="other_in_kind_benefits_housing_80_percent",
    label_en="Other in-kind benefits (80% housing)",
    label_ar="مزايا عينية اخرى (80% سكن)",
    codes=(
        3226100000,
        3226200000,
        3226300000,
        3226400000,
        3226500000,
        3228000000,
    ),
)


GL_SOCIAL_INSURANCE_FOR_EMPLOYEES = GLAccount(
    id="social_insurance_for_employees",
    label_en="Social insurance for employees",
    label_ar="التأمينات الاجتماعية للعاملين",
    codes=(3231000000,),
)

GL_PRIVATE_INSURANCE_FUND_AND_PILOTS_SUPPORT = GLAccount(
    id="employees_private_insurance_fund_and_pilots_support",
    label_en="Employees’ private insurance fund and pilots’ support",
    label_ar="صندوق التأمين الخاص بالعاملين ودعم الطيارين",
    codes=(
        3232000000,
        3232100000,
        3232200000,
        3232300000,
    ),
)

GL_SOCIAL_INSURANCE_FOR_EMPLOYEES_ABROAD = GLAccount(
    id="social_insurance_for_employees_working_abroad",
    label_en="Social insurance for employees working abroad",
    label_ar="التأمينات الاجتماعية للعاملين بالخارج",
    codes=(
        3233000000,
        3234000000,
    ),
)

GL_BUILDING_AND_CONSTRUCTION_MAINTENANCE = GLAccount(
    id="building_and_construction_maintenance",
    label_en="Building and construction maintenance",
    label_ar="صيانه مبانى وانشاءات",
    codes=(
        3300000000,
        3311200000,
    ),
)

GL_MACHINERY_AND_EQUIPMENT_MAINTENANCE = GLAccount(
    id="machinery_and_equipment_maintenance",
    label_en="Machinery and equipment maintenance",
    label_ar="صيانه الات ومعدات",
    codes=(3311500000,),
)

GL_VEHICLE_MAINTENANCE = GLAccount(
    id="vehicle_maintenance",
    label_en="Vehicle maintenance",
    label_ar="صيانه سيارات",
    codes=(3311610000,),
)

GL_AIRCRAFT_MAINTENANCE_AND_OVERHAUL = GLAccount(
    id="aircraft_maintenance_and_overhaul",
    label_en="Aircraft maintenance and overhaul",
    label_ar="صيانه وعمره طائرات",
    codes=(
        3311630000,
        3311630100,
        3311630200,
        3311630300,
        3311630400,
        3311630500,
        3311630600,
        3311630700,
        3311630800,
        3311630900,
        3311630902,
        3311630903,
        3311630901,
        3311630904,
        3311630905,
    ),
)

GL_OFFICE_FURNITURE_AND_EQUIPMENT_MAINTENANCE = GLAccount(
    id="office_furniture_and_equipment_maintenance",
    label_en="Office furniture and equipment maintenance",
    label_ar="صيانه اثاث ومعدات مكاتب",
    codes=(
        3311710000,
        3311720000,
    ),
)

GL_ADVERTISING_AND_PUBLICITY = GLAccount(
    id="advertising_and_publicity",
    label_en="Advertising and publicity",
    label_ar="دعايه واعلان",
    codes=(
        3314110000,
        3314120000,
        3314130000,
        3314140000,
        3314150000,
        3314160000,
        3314170000,
        3314180000,
        3314190000,
        3314510000,
        3314610000,
        3314620000,
        3314630000,
        3314640000,
    ),
)

GL_SALES_PROMOTION = GLAccount(
    id="sales_promotion",
    label_en="Sales promotion",
    label_ar="تنشيط مبيعات",
    codes=(3314200000,),
)

GL_PRINTING_AND_EXPENSES = GLAccount(
    id="printing_and_expenses",
    label_en="Printing and expenses",
    label_ar="مطبوعات و نفقات",
    codes=(
        3314310000,
        3314320000,
        3314330000,
    ),
)

GL_PUBLIC_RELATIONS_AND_RECEPTION = GLAccount(
    id="public_relations_and_reception",
    label_en="Public relations and reception",
    label_ar="علاقات عامه واستقبال",
    codes=(3314400000,),
)

GL_TRAVEL_AND_TRANSPORTATION_ALLOWANCE = GLAccount(
    id="travel_and_transportation_allowance",
    label_en="Travel and transportation allowance",
    label_ar="بدل سفر وانتقالات",
    codes=(
        3315111000,
        3315112000,
        3315113000,
        3315114000,
        3315110000,
        3315210000,
        3315220000,
    ),
)

GL_FIXED_TRANSPORTATION_ALLOWANCE = GLAccount(
    id="fixed_transportation_allowance",
    label_en="Fixed transportation allowance",
    label_ar="بدل انتقال ثابت",
    codes=(3315300000,),
)

GL_TELEPHONES = GLAccount(
    id="telephones",
    label_en="Telephones",
    label_ar="تليفونات",
    codes=(
        3315410000,
        3315411000,
        3315420000,
        3315430000,
        3315440000,
    ),
)

GL_TELEGRAPHS_SITA = GLAccount(
    id="telegraphs_sita",
    label_en="Telegraphs (SITA)",
    label_ar="تلغرافات (سيتا)",
    codes=(
        3315510000,
        3315520000,
    ),
)

GL_MAIL = GLAccount(
    id="mail",
    label_en="Mail",
    label_ar="بريد",
    codes=(3315600000,),
)

GL_RENTAL_OF_MACHINERY_AND_EQUIPMENT = GLAccount(
    id="rental_of_machinery_and_equipment",
    label_en="Rental of machinery and equipment",
    label_ar="ايجار الات ومعدات",
    codes=(3316100000,),
)

GL_AIRCRAFT_RENTAL = GLAccount(
    id="aircraft_rental",
    label_en="Aircraft rental",
    label_ar="ايجار طائرات",
    codes=(
        3316210000,
        3316210001,
        3316210002,
        3316210003,
        3316210004,
        3316210005,
    ),
)

GL_RENTAL_OF_TRANSPORTATION_VEHICLES = GLAccount(
    id="rental_of_transportation_vehicles",
    label_en="Rental of transportation/vehicles",
    label_ar="ايجار وسائل نقل / سيارات",
    codes=(3316300000,),
)

GL_RENTAL_OF_SOFTWARE_AND_SYSTEMS = GLAccount(
    id="rental_of_software_and_systems",
    label_en="Rental of software and systems",
    label_ar="ايجار برامج ونظم",
    codes=(
        3316500000,
        3311800000,
    ),
)

GL_SUBSCRIPTIONS_TO_LOCAL_AUTHORITIES = GLAccount(
    id="subscriptions_to_local_authorities",
    label_en="Subscriptions to local authorities",
    label_ar="اشتراكات فى هيئات محليه",
    codes=(3318110000,),
)

GL_SUBSCRIPTIONS_TO_INTERNATIONAL_ORGANIZATIONS = GLAccount(
    id="subscriptions_to_international_organizations",
    label_en="Subscriptions to international organizations",
    label_ar="اشتراكات فى هيئات دوليه",
    codes=(
        3318120000,
        3318130000,
        3318140000,
        3318142000,
        3318141000,
    ),
)

GL_INSURANCE_EXPENSES = GLAccount(
    id="insurance_expenses",
    label_en="Insurance expenses",
    label_ar="نفقات تآمين",
    codes=(
        3318200100,
        3318200200,
        3318200300,
        3318200400,
        3318200500,
        3318200600,
        3318200601,
        3318200602,
        3318200603,
        3318200700,
        3318200800,
        3318200900,
        3318201000,
        3318201100,
        3318201200,
        3318201300,
        3318201400,
        3318201500,
        3318201600,
        3318201700,
        3318201800,
        3318201900,
        3318210000,
        3318233000,
    ),
)

GL_TRAINING_PROGRAM_COSTS = GLAccount(
    id="training_program_costs",
    label_en="Training program costs",
    label_ar="تكاليف البرامج التدريبيه",
    codes=(
        3318320000,
        3318330000,
        3318310000,
    ),
)

GL_EXECUTIVE_AUTHORITY_EXPENSES = GLAccount(
    id="executive_authority_expenses",
    label_en="Executive authority expenses",
    label_ar="مصروفات هيئه القياده",
    codes=(
        3318421000,
        3318422000,
        3318423000,
        3318424000,
        3318425000,
        3318426000,
        3318451400,
    ),
)

GL_LANDING_AND_ACCOMMODATION_FEES = GLAccount(
    id="landing_and_accommodation_fees",
    label_en="Landing and accommodation fees",
    label_ar="رسوم نزول وايواء",
    codes=(
        3318510000,
        3318511000,
        3318520000,
        3318521000,
    ),
)

GL_RECEPTION_AND_TRANSFER_EXPENSES = GLAccount(
    id="reception_and_transfer_expenses",
    label_en="Reception and transfer expenses",
    label_ar="مصاريف استقبال وترحيل",
    codes=(
        3318530000,
        3318531000,
        3318531100,
        3318531200,
        3318532000,
        3318533000,
        3318534000,
        3318535000,
    ),
)

GL_PASSENGER_LODGING = GLAccount(
    id="passenger_lodging",
    label_en="Passenger lodging",
    label_ar="مبيت ركاب",
    codes=(
        3318550000,
        3318551000,
        3318560000,
    ),
)

GL_TRANSIT_OVERFLIGHT_FEES = GLAccount(
    id="transit_overflight_fees",
    label_en="Transit/overflight fees",
    label_ar="رسوم عبور",
    codes=(
        3318540000,
        3318541000,
        3318542000,
    ),
)

GL_SERVICES_PROVIDED_ON_AIRCRAFT = GLAccount(
    id="services_provided_on_aircraft",
    label_en="Services provided on aircraft",
    label_ar="خدمات مؤداه على الطائرات",
    codes=(
        3318570000,
        3318570100,
        3318570200,
        3318570300,
        3318570400,
        3318570500,
        3318570600,
        3318570700,
        3318570800,
        3318570900,
        3318571000,
        3318571100,
        3318571200,
        3318571300,
        3318571400,
        3318580000,
    ),
)

GL_BONUSES_FOR_NON_EMPLOYEES = GLAccount(
    id="bonuses_for_non_employees",
    label_en="Bonuses for non-employees",
    label_ar="مكافأت لغير العاملين",
    codes=(3318610000,),
)

GL_TAXES_AND_FEES_PAID_TO_FOREIGN_GOVERNMENTS = GLAccount(
    id="taxes_and_fees_paid_to_foreign_governments",
    label_en="Taxes and fees paid to foreign governments",
    label_ar="ضرائب ورسوم مدفوعه لحكومات اجنبيه",
    codes=(3318620000,),
)

GL_BANK_COMMISSIONS_AND_EXPENSES = GLAccount(
    id="bank_commissions_and_expenses",
    label_en="Bank commissions and expenses",
    label_ar="عموله ومصروفات بنك",
    codes=(
        3318630000,
        3318640000,
    ),
)

GL_LEGAL_EXPENSES = GLAccount(
    id="legal_expenses",
    label_en="Legal expenses",
    label_ar="مصروفات قضائيه",
    codes=(3318650000,),
)

GL_PENSION_RELATED_MEDICAL_CARE = GLAccount(
    id="pension_related_medical_care",
    label_en="Pension-related medical care",
    label_ar="علاج المعاشات",
    codes=(3318710000,),
)

GL_MISCELLANEOUS_SERVICE_EXPENSES = GLAccount(
    id="miscellaneous_service_expenses",
    label_en="Miscellaneous service expenses",
    label_ar="نفقات خدميه متنوعه",
    codes=(
        3317110000,
        3317200000,
        3317210000,
        3317400000,
        3318611000,
        3318660000,
        3318671000,
        3318672000,
        3318673000,
        3318674000,
        3318675000,
        3318676000,
        3318677000,
        3318678000,
        3318679000,
        3318680000,
        3318681000,
        3318682000,
        3318682100,
        3318683000,
        3318684100,
        3318684200,
        3318684500,
        3318684900,
        3318685100,
        3318685300,
        3318685400,
        3318685500,
        3318685600,
        3318685800,
        3318685900,
        3318686000,
        3318687000,
        3318688000,
        3318689200,
        3318700000,
        3318720000,
        3318730000,
        3318740000,
        3321000000,
        3321000001,
        3318760000,
    ),
)

GL_DEPRECIATION_OF_BUILDINGS_AND_CONSTRUCTION = GLAccount(
    id="depreciation_of_buildings_and_construction",
    label_en="Depreciation of buildings and construction",
    label_ar="اهلاك مبانى وانشاءات",
    codes=(3321200000,),
)

GL_DEPRECIATION_OF_MACHINERY_AND_EQUIPMENT = GLAccount(
    id="depreciation_of_machinery_and_equipment",
    label_en="Depreciation of machinery and equipment",
    label_ar="اهلاك الات ومعدات",
    codes=(3321300000,),
)

GL_DEPRECIATION_OF_TRANSPORTATION_VEHICLES_ENGINES_AND_CIRCULATING_UNITS = GLAccount(
    id="depreciation_of_transportation_vehicles_engines_and_circulating_units",
    label_en="Depreciation of Transportation vehicles, engines, and circulating units",
    label_ar="اهلاك وسائل نقل سيارات محركات ووحدات متداولة",
    codes=(
        3321421000,
        3321422000,
        3321423000,
        3321424000,
        3321425000,
    ),
)

GL_DEPRECIATION_OF_TOOLS_AND_INSTRUMENTS = GLAccount(
    id="depreciation_of_tools_and_instruments",
    label_en="Depreciation of tools and instruments",
    label_ar="اهلاك عدد و اوات",
    codes=(3321500000,),
)

GL_DEPRECIATION_OF_OFFICE_FURNITURE_AND_EQUIPMENT = GLAccount(
    id="depreciation_of_office_furniture_and_equipment",
    label_en="Depreciation of office furniture and equipment",
    label_ar="اهلاك اثاث ومعدات مكاتب",
    codes=(
        3321610000,
        3321620000,
    ),
)

GL_DEPRECIATION_OF_INTANGIBLE_ASSETS_AND_CAPITALIZED_EXPENSES = GLAccount(
    id="depreciation_of_intangible_assets_and_capitalized_expenses",
    label_en="Depreciation of intangible assets and capitalized expenses",
    label_ar="اهلاك الاصول غير الملموسة والنفقات المرسملة",
    codes=(
        3322010000,
        3322152100,
    ),
)

GL_INTEREST_PAYABLE = GLAccount(
    id="interest_payable",
    label_en="Interest payable",
    label_ar="فوائد مدينة",
    codes=(3331000000,),
)

GL_RENT_OF_REAL_ESTATE_LAND_AND_BUILDINGS = GLAccount(
    id="rent_of_real_estate_land_and_buildings",
    label_en="Real estate rent (land and buildings)",
    label_ar="ايجار عقارات (اراضى و مبانى)",
    codes=(
        3341000000,
        3343110000,
        3343120000,
        3344000000,
    ),
)

GL_PROPERTY_TAXES = GLAccount(
    id="property_taxes",
    label_en="Property taxes",
    label_ar="ضرائب عقارية",
    codes=(3352000000,),
)

GL_DOMESTIC_TAXES_AND_STAMPS = GLAccount(
    id="domestic_taxes_and_stamps",
    label_en="Domestic taxes and stamps",
    label_ar="ضرائب و دمغات بالداخل",
    codes=(
        3361100000,
        3361120000,
        3361200000,
        3361300000,
        3361300001,
        3361310000,
        3361320000,
        3361400000,
        3361400200,
        3361410000,
    ),
)

GL_HEALTH_INSURANCE_CONTRIBUTIONS = GLAccount(
    id="health_insurance_contributions",
    label_en="Health insurance contributions",
    label_ar="مساهمه التامين الصحي",
    codes=(3361600000,),
)

GL_CIVIL_AVIATION_SUPPORT_AND_DEVELOPMENT_FUND = GLAccount(
    id="civil_aviation_support_and_development_fund",
    label_en="Civil aviation support and development fund",
    label_ar="صندوق دعم وتطوير الطيران المدنى",
    codes=(3361400100,),
)

GL_ACCRUED_BURDENS_AND_LOSSES = GLAccount(
    id="accrued_burdens_and_losses",
    label_en="Accrued burdens and losses",
    label_ar="أعباء وخسائر مستحقة",
    codes=(3500000000,),
)

GL_PROVISIONS_OTHER_THAN_DEPRECIATION = GLAccount(
    id="provisions_other_than_depreciation",
    label_en="Provisions other than depreciation",
    label_ar="مخصصات بخلاف الاهلاك",
    codes=(3510000000,),
)

GL_BAD_DEBTS = GLAccount(
    id="bad_debts",
    label_en="Bad debts",
    label_ar="ديون معدومه",
    codes=(3520000000,),
)

GL_COMPENSATION_AND_FINES = GLAccount(
    id="compensation_and_fines",
    label_en="Compensation and fines",
    label_ar="تعويضات وغرامات",
    codes=(3543000000,),
)

GL_DONATIONS_AND_AID = GLAccount(
    id="donations_and_aid",
    label_en="Donations and aid",
    label_ar="تبرعات واعانات",
    codes=(3544000000,),
)

GL_FOREIGN_EXCHANGE_LOSSES = GLAccount(
    id="foreign_exchange_losses",
    label_en="Foreign exchange losses",
    label_ar="خسائر فروق عملة",
    codes=(
        3550000000,
        3551000000,
        3552000000,
    ),
)

GL_PRIOR_YEARS_EXPENSES = GLAccount(
    id="prior_years_expenses",
    label_en="Prior years expenses",
    label_ar="مصروفات سنوات سابقة",
    codes=(3560000000,),
)

GL_CAPITAL_LOSSES = GLAccount(
    id="capital_losses",
    label_en="Capital losses",
    label_ar="خسائر رأسمالية",
    codes=(
        3570000000,
        3571000000,
        3571200000,
    ),
)

GL_EXTRAORDINARY_LOSSES = GLAccount(
    id="extraordinary_losses",
    label_en="Extraordinary losses",
    label_ar="خسائر غير عادية",
    codes=(3580000000,),
)

GL_INCOME_TAXES = GLAccount(
    id="income_taxes",
    label_en="Income taxes",
    label_ar="ضرائب الدخل",
    codes=(3590000000,),
)
