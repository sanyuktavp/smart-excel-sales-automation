
# Smart Excel Sales Automation System

## Overview

A Python-based Excel automation application that
combines multiple sales files, cleans data,
calculates business metrics and generates
automated Excel reports.

## Features

- Multiple Excel file processing
- Automated data cleaning
- Duplicate record removal
- Revenue calculations
- Product-wise sales analysis
- Region-wise sales analysis
- Monthly sales reporting
- Excel charts and formatting
- Execution logging

## Technologies

- Python
- Pandas
- OpenPyXL

## Project Structure

```text
excel_automation_system/
├── input/
├── output/
├── logs/
├── src/
│   ├── __init__.py
│   ├── data_loader.py
│   ├── data_cleaner.py
│   ├── report_generator.py
│   ├── create_sample_data.py
│   └── main.py
├── requirements.txt
├── README.md
└── .gitignore
```

## Installation

1. Clone the repository.
2. Create a virtual environment.
3. Install dependencies:

```bash
pip install -r requirements.txt
```

## Execution

Generate sample data:

```bash
python -m src.create_sample_data
```

Run automation:

```bash
python -m src.main
```

## Output

The application generates:

`output/Sales_Automation_Report.xlsx`

## Author

Python Automation Developer

## Project Screenshots

### Sales Summary
![Sales Summary](screenshots/summary.png)

### Product-wise Sales Analysis
![Product Summary](screenshots/product_summary.png)

### Cleaned Sales Data
![Cleaned Sales](screenshots/cleaned_sales.png)

### Application Execution
![Execution](screenshots/execution.png)
