import pandas as pd
import random
from datetime import datetime, timedelta

products = [
    "Laptop",
    "Phone",
    "Monitor",
    "Printer",
    "Keyboard"
]

regions = [
    "Nairobi",
    "Mombasa",
    "Kisumu",
    "Nakuru"
]

salespeople = [
    "John",
    "Mary",
    "Kevin",
    "Grace",
    "Peter"
]

rows = []

start_date = datetime(2025, 1, 1)

for i in range(1000):

    rows.append([
        start_date + timedelta(
            days=random.randint(0, 364)
        ),
        random.choice(products),
        random.choice(regions),
        random.choice(salespeople),
        random.randint(
            5000,
            150000
        )
    ])

df = pd.DataFrame(
    rows,
    columns=[
        "Date",
        "Product",
        "Region",
        "Salesperson",
        "Revenue"
    ]
)

df.to_excel(
    "data/raw/sales_data.xlsx",
    index=False
)

print("Workbook generated.")
