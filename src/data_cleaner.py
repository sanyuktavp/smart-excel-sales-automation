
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

    # Preserve original records
    df["_original_index"] = range(len(df))

    # Track rejection reasons
    rejection_reasons = [[] for _ in range(len(df))]

    def add_reason(mask, reason):

        for position in range(len(df)):

            if bool(mask.iloc[position]):
                rejection_reasons[position].append(reason)

    # ---------------------------------------
    # TEXT VALIDATION
    # ---------------------------------------

    for col in ["order_id", "product", "region"]:

        df[col] = df[col].astype("string").str.strip()

    add_reason(
        df["order_id"].isna() | (df["order_id"] == ""),
        "Missing order ID"
    )

    add_reason(
        df["product"].isna() | (df["product"] == ""),
        "Missing product"
    )

    add_reason(
        df["region"].isna() | (df["region"] == ""),
        "Missing region"
    )

    # ---------------------------------------
    # DATE VALIDATION
    # ---------------------------------------

    original_dates = df["order_date"]

    df["order_date"] = pd.to_datetime(
        original_dates,
        errors="coerce"
    )

    add_reason(
        df["order_date"].isna(),
        "Missing or invalid order date"
    )

    # ---------------------------------------
    # QUANTITY VALIDATION
    # ---------------------------------------

    df["quantity"] = pd.to_numeric(
        df["quantity"],
        errors="coerce"
    )

    add_reason(
        df["quantity"].isna(),
        "Missing or invalid quantity"
    )

    add_reason(
        df["quantity"].notna() & (df["quantity"] <= 0),
        "Quantity must be greater than zero"
    )

    add_reason(
        df["quantity"].notna() &
        (df["quantity"] % 1 != 0),
        "Quantity must be a whole number"
    )

    # ---------------------------------------
    # PRICE VALIDATION
    # ---------------------------------------

    df["unit_price"] = pd.to_numeric(
        df["unit_price"],
        errors="coerce"
    )

    add_reason(
        df["unit_price"].isna(),
        "Missing or invalid unit price"
    )

    add_reason(
        df["unit_price"].notna() &
        (df["unit_price"] < 0),
        "Unit price cannot be negative"
    )

    # ---------------------------------------
    # DUPLICATE VALIDATION
    # ---------------------------------------

    already_invalid = pd.Series(
        [bool(reasons) for reasons in rejection_reasons],
        index=df.index
    )

    valid_candidates = df.loc[~already_invalid]

    duplicate_mask = valid_candidates["order_id"].duplicated(
        keep="first"
    )

    duplicate_indices = valid_candidates.index[duplicate_mask]

    for index in duplicate_indices:
        position = df.index.get_loc(index)

        rejection_reasons[position].append(
            "Duplicate order ID"
        )

    # ---------------------------------------
    # SPLIT ACCEPTED AND REJECTED DATA
    # ---------------------------------------

    df["rejection_reason"] = [
        "; ".join(reasons)
        for reasons in rejection_reasons
    ]

    rejected_data = df[
        df["rejection_reason"] != ""
    ].copy()

    clean_data = df[
        df["rejection_reason"] == ""
    ].copy()

    # Remove internal tracking column
    clean_data.drop(
        columns=["_original_index", "rejection_reason"],
        inplace=True
    )

    rejected_data.drop(
        columns=["_original_index"],
        inplace=True
    )

    # Calculate revenue for accepted records
    clean_data["revenue"] = (
        clean_data["quantity"] *
        clean_data["unit_price"]
    )

    clean_data["month"] = (
        clean_data["order_date"]
        .dt.to_period("M")
        .astype(str)
    )

    clean_data.sort_values(
        "order_date",
        inplace=True
    )

    clean_data.reset_index(
        drop=True,
        inplace=True
    )

    rejected_data.reset_index(
        drop=True,
        inplace=True
    )

    return clean_data, rejected_data
