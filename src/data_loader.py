
from pathlib import Path
import pandas as pd


def load_sales_files(input_folder: str) -> pd.DataFrame:
    """
    Read and combine all Excel files from the input folder.
    """

    folder = Path(input_folder)

    if not folder.exists():
        raise FileNotFoundError(
            f"Input folder does not exist: {folder}"
        )

    files = list(folder.glob("*.xlsx"))

    # Ignore temporary Excel files
    files = [
        file for file in files
        if not file.name.startswith("~$")
    ]

    if not files:
        raise FileNotFoundError(
            "No Excel files found in input folder."
        )

    dataframes = []

    for file in files:
        print(f"Reading file: {file.name}")

        df = pd.read_excel(file)

        # Track the source file
        df["source_file"] = file.name

        dataframes.append(df)

    combined_df = pd.concat(
        dataframes,
        ignore_index=True
    )

    print(f"Total records loaded: {len(combined_df)}")

    return combined_df
