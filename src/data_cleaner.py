
import pandas as pd


REQUIRED_COLUMNS = [
    "order_id",
    "order_date",
    "product",
    "region",
    "quantity",
    "unit_price"
]


def clean_sales_data(df: pd.DataFrame):

    df = df.copy()

    # Standardise column names
    df.columns = (
        df.columns
        .str.strip()
        .str.lower()
        .str.replace(" ", "_")
    )

    # Validate required columns
    missing_columns = [
        col for col in REQUIRED_COLUMNS
        if col not in df.columns
    ]

    if missing_columns:
        raise ValueError(
            f"Missing columns: {missing_columns}"
        )

    # Clean text fields
    for col in ["order_id", "product", "region"]:
        df[col] = df[col].astype("string").str.strip()

    # Convert dates
    df["order_date"] = pd.to_datetime(
        df["order_date"],
        errors="coerce"
    )

    # Convert numeric fields
    df["quantity"] = pd.to_numeric(
        df["quantity"],
        errors="coerce"
    )

    df["unit_price"] = pd.to_numeric(
        df["unit_price"],
        errors="coerce"
    )

    # Remove records with missing essential values
    df = df.dropna(
        subset=REQUIRED_COLUMNS
    )

    # Remove invalid business values
    df = df[
        (df["quantity"] > 0) &
        (df["unit_price"] >= 0) &
        (df["order_id"] != "") &
        (df["product"] != "") &
        (df["region"] != "")
    ]

    # Remove duplicate orders
    df = df.drop_duplicates(
        subset=["order_id"],
        keep="first"
    )

    # Calculate revenue
    df["revenue"] = (
        df["quantity"] * df["unit_price"]
    )

    # Add monthly period
    df["month"] = (
        df["order_date"].dt.to_period("M").astype(str)
    )

    df = df.sort_values("order_date")

    df.reset_index(drop=True, inplace=True)

    return df
