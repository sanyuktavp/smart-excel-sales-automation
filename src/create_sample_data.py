
from pathlib import Path
import pandas as pd


BASE_DIR = Path(__file__).resolve().parent.parent
INPUT_FOLDER = BASE_DIR / "input"

INPUT_FOLDER.mkdir(
    parents=True,
    exist_ok=True
)

sample_data = {
    "sales_january.xlsx": [
        ["ORD001", "2026-01-05", "Laptop", "Pune", 2, 45000],
        ["ORD002", "2026-01-08", "Mouse", "Mumbai", 5, 500],
        ["ORD003", "2026-01-12", "Keyboard", "Pune", 3, 1200],
        ["ORD004", "2026-01-18", "Monitor", "Delhi", 2, 12000],
    ],

    "sales_february.xlsx": [
        ["ORD005", "2026-02-03", "Laptop", "Mumbai", 1, 45000],
        ["ORD006", "2026-02-09", "Mouse", "Delhi", 8, 500],
        ["ORD007", "2026-02-15", "Keyboard", "Pune", 4, 1200],
        ["ORD008", "2026-02-20", "Monitor", "Mumbai", 3, 12000],
    ],

    "sales_march.xlsx": [
        ["ORD009", "2026-03-02", "Laptop", "Delhi", 2, 45000],
        ["ORD010", "2026-03-10", "Mouse", "Pune", 10, 500],
        ["ORD011", "2026-03-17", "Keyboard", "Mumbai", 2, 1200],
        ["ORD012", "2026-03-22", "Monitor", "Pune", 1, 12000],
    ]
}

columns = [
    "order_id",
    "order_date",
    "product",
    "region",
    "quantity",
    "unit_price"
]

for filename, records in sample_data.items():

    df = pd.DataFrame(
        records,
        columns=columns
    )

    df.to_excel(
        INPUT_FOLDER / filename,
        index=False
    )

    print(f"Created: {filename}")

print("Sample Excel files created successfully!")
