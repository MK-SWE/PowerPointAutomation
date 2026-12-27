If you prefer keeping everything in Python, here's a complete working example.

### Input GL Transactions

Imagine these are extracted from your ERP system:

```python
entries = [
    {"gl": 3122000000, "amount": 1000},
    {"gl": 3124100000, "amount": 500},
    {"gl": 3153000000, "amount": 750},

    {"gl": 3200000000, "amount": 3000},
    {"gl": 3211100000, "amount": 2500},
    {"gl": 3211200000, "amount": 1800},
    {"gl": 3211700000, "amount": 2200},

    {"gl": 9999999999, "amount": 100},  # Not mapped
]
```

### GL Group Definitions

```python
GL_GROUPS = {
    "Car Fuel": [
        3122000000,
        3124100000,
        3153000000
    ],

    "Wages": [
        3200000000,
        3211100000,
        3211200000,
        3211300000,
        3211400000,
        3211500000,
        3211600000,
        3211700000
    ]
}
```

### Full Script

```python
from collections import defaultdict

# -----------------------------
# Define GL Groups
# -----------------------------
GL_GROUPS = {
    "Car Fuel": [
        3122000000,
        3124100000,
        3153000000
    ],

    "Wages": [
        3200000000,
        3211100000,
        3211200000,
        3211300000,
        3211400000,
        3211500000,
        3211600000,
        3211700000
    ]
}

# -----------------------------
# Sample GL Transactions
# -----------------------------
entries = [
    {"gl": 3122000000, "amount": 1000},
    {"gl": 3124100000, "amount": 500},
    {"gl": 3153000000, "amount": 750},

    {"gl": 3200000000, "amount": 3000},
    {"gl": 3211100000, "amount": 2500},
    {"gl": 3211200000, "amount": 1800},
    {"gl": 3211700000, "amount": 2200},

    {"gl": 9999999999, "amount": 100}
]

# -----------------------------
# Build GL -> Group Mapping
# -----------------------------
gl_to_group = {}

for group_name, gl_accounts in GL_GROUPS.items():
    for gl in gl_accounts:
        gl_to_group[gl] = group_name

# -----------------------------
# Calculate Totals
# -----------------------------
group_totals = defaultdict(float)

for entry in entries:
    gl = entry["gl"]
    amount = entry["amount"]

    group = gl_to_group.get(gl, "Unmapped")
    group_totals[group] += amount

# -----------------------------
# Print Results
# -----------------------------
print("=" * 40)
print("GL GROUP SUMMARY")
print("=" * 40)

grand_total = 0

for group, total in group_totals.items():
    print(f"{group:<15} : {total:,.2f}")
    grand_total += total

print("-" * 40)
print(f"{'Grand Total':<15} : {grand_total:,.2f}")
```

### Output

```text
========================================
GL GROUP SUMMARY
========================================
Car Fuel       : 2,250.00
Wages          : 9,500.00
Unmapped       : 100.00
----------------------------------------
Grand Total    : 11,850.00
```

### More Advanced Structure

If you're automating financial reports, I recommend adding report line codes:

```python
GL_GROUPS = {
    "5100 - Car Fuel": [
        3122000000,
        3124100000,
        3153000000
    ],

    "5200 - Wages": [
        3200000000,
        3211100000,
        3211200000,
        3211300000,
        3211400000,
        3211500000,
        3211600000,
        3211700000
    ]
}
```

Then your Python script can directly produce a Profit & Loss or Cost Center report without additional mapping steps.

If you're reading GL data from Excel with columns like `GL Account`, `Debit`, `Credit`, and `Balance`, I can show a version that loads the file automatically and generates the grouped report.