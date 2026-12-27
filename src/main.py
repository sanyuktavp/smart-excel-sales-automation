
import logging
from pathlib import Path

from .data_loader import load_sales_files
from .data_cleaner import clean_sales_data
from .report_generator import generate_report


BASE_DIR = Path(__file__).resolve().parent.parent

INPUT_FOLDER = BASE_DIR / "input"
OUTPUT_FOLDER = BASE_DIR / "output"
LOG_FOLDER = BASE_DIR / "logs"


def setup_logging():

    LOG_FOLDER.mkdir(
        parents=True,
        exist_ok=True
    )

    logging.basicConfig(
        filename=LOG_FOLDER / "automation.log",
        level=logging.INFO,
        format=(
            "%(asctime)s - %(levelname)s - %(message)s"
        )
    )


def main():

    setup_logging()

    try:
        logging.info("Automation started")

        # Step 1: Load Excel files
        raw_data = load_sales_files(
            str(INPUT_FOLDER)
        )

        original_count = len(raw_data)

        # Step 2: Clean data
        clean_data = clean_sales_data(
            raw_data
        )

        removed_count = (
            original_count - len(clean_data)
        )

        logging.info(
            "Records loaded: %s",
            original_count
        )

        logging.info(
            "Records removed: %s",
            removed_count
        )

        # Step 3: Generate report
        report = generate_report(
            clean_data,
            str(OUTPUT_FOLDER)
        )

        logging.info("Automation completed successfully")

        print("\n========== AUTOMATION SUMMARY ==========")
        print(f"Records loaded : {original_count}")
        print(f"Records cleaned: {len(clean_data)}")
        print(f"Records removed: {removed_count}")
        print(f"Total revenue  : {clean_data['revenue'].sum():,.2f}")
        print(f"Report saved   : {report}")
        print("========================================")

    except Exception as error:

        logging.exception(
            "Automation failed"
        )

        print(f"ERROR: {error}")


if __name__ == "__main__":
    main()
