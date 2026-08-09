"""
generate_sample_data.py
------------------------
Generates a realistic (synthetic) raw sales dataset and saves it as
data/raw_sales_data.xlsx

Intentionally includes messy data (missing values, duplicates,
inconsistent text casing) so the cleaning step in eda_analysis has
something real to do.
"""

import pandas as pd
import numpy as np
import random
from datetime import datetime, timedelta

np.random.seed(42)
random.seed(42)

# ---- Config ----
N_ROWS = 2000
START_DATE = datetime(2024, 1, 1)
END_DATE = datetime(2024, 12, 31)

regions = ["North", "South", "East", "West", "north", "SOUTH"]  # messy casing on purpose
categories = {
    "Electronics": ["Headphones", "Smartphone", "Laptop", "Smartwatch", "Tablet"],
    "Furniture": ["Office Chair", "Desk", "Bookshelf", "Sofa"],
    "Clothing": ["T-Shirt", "Jeans", "Jacket", "Sneakers"],
    "Groceries": ["Coffee", "Snacks", "Beverages", "Cereal"],
}
payment_modes = ["Credit Card", "UPI", "Net Banking", "Cash on Delivery"]

def random_date():
    delta = END_DATE - START_DATE
    return START_DATE + timedelta(days=random.randint(0, delta.days))

rows = []
for i in range(1, N_ROWS + 1):
    category = random.choice(list(categories.keys()))
    product = random.choice(categories[category])
    unit_price = round(random.uniform(200, 60000), 2)
    quantity = random.randint(1, 10)
    discount_pct = random.choice([0, 0, 0, 5, 10, 15, 20])  # mostly no discount
    region = random.choice(regions)
    order_date = random_date()

    revenue = round(unit_price * quantity * (1 - discount_pct / 100), 2)

    rows.append({
        "OrderID": f"ORD{1000 + i}",
        "OrderDate": order_date,
        "Region": region,
        "Category": category,
        "Product": product,
        "UnitPrice": unit_price,
        "Quantity": quantity,
        "DiscountPct": discount_pct,
        "Revenue": revenue,
        "PaymentMode": random.choice(payment_modes),
    })

df = pd.DataFrame(rows)

# ---- Inject messiness (realistic data problems) ----
# 1. Missing values
missing_idx = np.random.choice(df.index, size=40, replace=False)
df.loc[missing_idx, "Region"] = np.nan

missing_idx2 = np.random.choice(df.index, size=25, replace=False)
df.loc[missing_idx2, "PaymentMode"] = np.nan

# 2. Duplicate rows
dupes = df.sample(15, random_state=1)
df = pd.concat([df, dupes], ignore_index=True)

# 3. Negative quantity typos (data entry errors)
typo_idx = np.random.choice(df.index, size=8, replace=False)
df.loc[typo_idx, "Quantity"] = -df.loc[typo_idx, "Quantity"]

# Shuffle rows
df = df.sample(frac=1, random_state=7).reset_index(drop=True)

# ---- Save ----
output_path = "/home/claude/sales-analytics-project/data/raw_sales_data.xlsx"
df.to_excel(output_path, index=False, sheet_name="RawSales")
print(f"Saved {len(df)} rows to {output_path}")
