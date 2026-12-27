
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
        format="%(asctime)s - %(levelname)s - %(message)s",
        force=True
    )


def main():

    setup_logging()

    try:

        logging.info("Automation started")

        # STEP 1: LOAD SALES DATA
        print("\nLoading sales files...")

        raw_data = load_sales_files(
            str(INPUT_FOLDER)
        )

        original_count = len(raw_data)

        print(f"Records loaded: {original_count}")

        # STEP 2: CLEAN AND VALIDATE DATA
        print("\nCleaning and validating data...")

        clean_data, rejected_data = clean_sales_data(
            raw_data
        )

        accepted_count = len(clean_data)
        rejected_count = len(rejected_data)

        # STEP 3: DATA QUALITY SUMMARY
        print("\n========== DATA QUALITY SUMMARY ==========")

        print(f"Total records    : {original_count}")
        print(f"Accepted records : {accepted_count}")
        print(f"Rejected records : {rejected_count}")

        print("==========================================")

        logging.info(
            "Total records: %s",
            original_count
        )

        logging.info(
            "Accepted records: %s",
            accepted_count
        )

        logging.info(
            "Rejected records: %s",
            rejected_count
        )

        if clean_data.empty:

            raise ValueError(
                "No valid sales records available for reporting."
            )

        # STEP 4: GENERATE EXCEL REPORT
        print("\nGenerating Excel report...")

        report = generate_report(
            clean_data,
            rejected_data,
            str(OUTPUT_FOLDER)
        )

        # STEP 5: FINAL SUMMARY
        print("\n========== AUTOMATION SUMMARY ==========")

        print(f"Records loaded  : {original_count}")
        print(f"Records accepted: {accepted_count}")
        print(f"Records rejected: {rejected_count}")

        print(
            f"Total revenue   : ₹{clean_data['revenue'].sum():,.2f}"
        )

        print(f"Report saved    : {report}")

        print("========================================")

        logging.info(
            "Automation completed successfully"
        )

    except Exception as error:

        logging.exception(
            "Automation failed"
        )

        print(f"\nERROR: {error}")

        raise


if __name__ == "__main__":

    main()
