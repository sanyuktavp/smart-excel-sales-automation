
from pathlib import Path

import pandas as pd

from openpyxl.styles import (
    Font,
    PatternFill,
    Alignment
)
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter


# --------------------------------------------------
# COLOUR PALETTE
# --------------------------------------------------

DARK_BLUE = "17365D"
BLUE = "4472C4"
LIGHT_BLUE = "D9EAF7"
WHITE = "FFFFFF"
GREEN = "70AD47"
LIGHT_GREY = "F2F2F2"
DARK_GREY = "404040"
RED = "C00000"


# --------------------------------------------------
# HELPER: FORMAT WORKSHEETS
# --------------------------------------------------

def format_worksheet(worksheet):

    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    worksheet.sheet_view.showGridLines = False

    for cell in worksheet[1]:

        cell.font = Font(
            bold=True,
            color=WHITE,
            size=11
        )

        cell.fill = PatternFill(
            fill_type="solid",
            fgColor=DARK_BLUE
        )

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    worksheet.row_dimensions[1].height = 25

    # Adjust column widths
    for column in worksheet.columns:

        max_length = 0

        column_letter = get_column_letter(
            column[0].column
        )

        for cell in column:

            if cell.value is not None:

                max_length = max(
                    max_length,
                    len(str(cell.value))
                )

        worksheet.column_dimensions[
            column_letter
        ].width = min(max_length + 4, 35)

    # Format revenue and price columns
    for row in worksheet.iter_rows(min_row=2):

        for cell in row:

            header = worksheet.cell(
                row=1,
                column=cell.column
            ).value

            if header and str(header).lower() in [
                "revenue",
                "total_revenue",
                "unit_price"
            ]:

                cell.number_format = '₹#,##0.00'


# --------------------------------------------------
# HELPER: CREATE KPI CARD
# --------------------------------------------------

def create_kpi_card(
    worksheet,
    start_col,
    end_col,
    title,
    value,
    start_row=4,
    number_format="General"
):

    # KPI heading
    worksheet.merge_cells(
        start_row=start_row,
        start_column=start_col,
        end_row=start_row,
        end_column=end_col
    )

    heading = worksheet.cell(
        row=start_row,
        column=start_col
    )

    heading.value = title

    heading.fill = PatternFill(
        fill_type="solid",
        fgColor=DARK_BLUE
    )

    heading.font = Font(
        color=WHITE,
        bold=True,
        size=11
    )

    heading.alignment = Alignment(
        horizontal="center",
        vertical="center"
    )

    # KPI value
    worksheet.merge_cells(
        start_row=start_row + 1,
        start_column=start_col,
        end_row=start_row + 2,
        end_column=end_col
    )

    value_cell = worksheet.cell(
        row=start_row + 1,
        column=start_col
    )

    value_cell.value = value

    value_cell.fill = PatternFill(
        fill_type="solid",
        fgColor=LIGHT_BLUE
    )

    value_cell.font = Font(
        color=DARK_BLUE,
        bold=True,
        size=18
    )

    value_cell.alignment = Alignment(
        horizontal="center",
        vertical="center"
    )

    value_cell.number_format = number_format


# --------------------------------------------------
# HELPER: CREATE DASHBOARD
# --------------------------------------------------

def create_dashboard(
    workbook,
    total_revenue,
    total_orders,
    total_quantity,
    top_product,
    accepted_records,
    rejected_records,
    total_records
):

    dashboard = workbook.create_sheet(
        "Dashboard",
        0
    )

    dashboard.sheet_view.showGridLines = False

    # Set column widths
    for column in range(1, 15):

        dashboard.column_dimensions[
            get_column_letter(column)
        ].width = 13

    # Dashboard title
    dashboard.merge_cells("A1:N1")

    title = dashboard["A1"]

    title.value = "SALES PERFORMANCE DASHBOARD"

    title.font = Font(
        color=WHITE,
        bold=True,
        size=20
    )

    title.fill = PatternFill(
        fill_type="solid",
        fgColor=DARK_BLUE
    )

    title.alignment = Alignment(
        horizontal="center",
        vertical="center"
    )

    dashboard.row_dimensions[1].height = 42

    # Subtitle
    dashboard.merge_cells("A2:N2")

    dashboard["A2"] = (
        "Automated Sales Analysis | Generated using Python"
    )

    dashboard["A2"].font = Font(
        color=DARK_GREY,
        italic=True,
        size=10
    )

    dashboard["A2"].alignment = Alignment(
        horizontal="center"
    )

    # ----------------------------------------------
    # EXISTING KPI CARDS
    # ----------------------------------------------

    create_kpi_card(
        dashboard,
        1, 3,
        "TOTAL REVENUE",
        total_revenue,
        4,
        '₹#,##0.00'
    )

    create_kpi_card(
        dashboard,
        4, 6,
        "TOTAL ORDERS",
        total_orders,
        4,
        '#,##0'
    )

    create_kpi_card(
        dashboard,
        7, 9,
        "QUANTITY SOLD",
        total_quantity,
        4,
        '#,##0'
    )

    create_kpi_card(
        dashboard,
        10, 14,
        "TOP PRODUCT",
        top_product,
        4
    )

    # ----------------------------------------------
    # NEW DATA QUALITY KPI CARDS
    # ----------------------------------------------

    data_quality = (
        accepted_records / total_records * 100
        if total_records > 0
        else 0
    )

    create_kpi_card(
        dashboard,
        1, 4,
        "ACCEPTED RECORDS",
        accepted_records,
        8,
        '#,##0'
    )

    create_kpi_card(
        dashboard,
        5, 9,
        "REJECTED RECORDS",
        rejected_records,
        8,
        '#,##0'
    )

    create_kpi_card(
        dashboard,
        10, 14,
        "DATA QUALITY",
        data_quality / 100,
        8,
        '0.0%'
    )

    # --------------------------------------------------
    # MONTHLY REVENUE LINE CHART
    # --------------------------------------------------

    monthly_sheet = workbook["Monthly Summary"]

    monthly_chart = LineChart()

    monthly_chart.title = "Monthly Revenue Trend"
    monthly_chart.y_axis.title = "Revenue (INR)"
    monthly_chart.x_axis.title = "Month"

    monthly_chart.style = 13
    monthly_chart.height = 8
    monthly_chart.width = 15

    monthly_data = Reference(
        monthly_sheet,
        min_col=3,
        min_row=1,
        max_row=monthly_sheet.max_row
    )

    monthly_categories = Reference(
        monthly_sheet,
        min_col=1,
        min_row=2,
        max_row=monthly_sheet.max_row
    )

    monthly_chart.add_data(
        monthly_data,
        titles_from_data=True
    )

    monthly_chart.set_categories(
        monthly_categories
    )

    monthly_chart.legend = None

    dashboard.add_chart(
        monthly_chart,
        "A13"
    )

    # --------------------------------------------------
    # REGION-WISE REVENUE BAR CHART
    # --------------------------------------------------

    region_sheet = workbook["Region Summary"]

    region_chart = BarChart()

    region_chart.type = "col"
    region_chart.style = 10
    region_chart.title = "Region-wise Revenue"
    region_chart.y_axis.title = "Revenue (INR)"
    region_chart.x_axis.title = "Region"

    region_chart.height = 8
    region_chart.width = 15

    region_data = Reference(
        region_sheet,
        min_col=3,
        min_row=1,
        max_row=region_sheet.max_row
    )

    region_categories = Reference(
        region_sheet,
        min_col=1,
        min_row=2,
        max_row=region_sheet.max_row
    )

    region_chart.add_data(
        region_data,
        titles_from_data=True
    )

    region_chart.set_categories(
        region_categories
    )

    region_chart.legend = None

    dashboard.add_chart(
        region_chart,
        "H13"
    )

    # --------------------------------------------------
    # PRODUCT-WISE REVENUE BAR CHART
    # --------------------------------------------------

    product_sheet = workbook["Product Summary"]

    product_chart = BarChart()

    product_chart.type = "bar"
    product_chart.style = 11
    product_chart.title = "Product-wise Revenue"
    product_chart.x_axis.title = "Revenue (INR)"
    product_chart.y_axis.title = "Product"

    product_chart.height = 8
    product_chart.width = 15

    product_data = Reference(
        product_sheet,
        min_col=3,
        min_row=1,
        max_row=product_sheet.max_row
    )

    product_categories = Reference(
        product_sheet,
        min_col=1,
        min_row=2,
        max_row=product_sheet.max_row
    )

    product_chart.add_data(
        product_data,
        titles_from_data=True
    )

    product_chart.set_categories(
        product_categories
    )

    product_chart.legend = None

    dashboard.add_chart(
        product_chart,
        "H29"
    )

    # Dashboard footer
    dashboard.merge_cells("A48:N48")

    dashboard["A48"] = (
        "Generated automatically by Smart Excel Sales Automation System"
    )

    dashboard["A48"].font = Font(
        italic=True,
        color=DARK_GREY,
        size=10
    )

    dashboard["A48"].alignment = Alignment(
        horizontal="center",
        vertical="center",
        wrap_text=True
    )

    dashboard.freeze_panes = "A3"

    return dashboard


# --------------------------------------------------
# MAIN REPORT GENERATOR
# --------------------------------------------------

def generate_report(
    clean_data: pd.DataFrame,
    rejected_data: pd.DataFrame,
    output_folder: str
):

    if clean_data.empty:
        raise ValueError(
            "Cannot generate report from empty sales data."
        )

    clean_data = clean_data.copy()
    rejected_data = rejected_data.copy()

    output_path = Path(output_folder)

    output_path.mkdir(
        parents=True,
        exist_ok=True
    )

    report_file = (
        output_path / "Sales_Automation_Report.xlsx"
    )

    # --------------------------------------------------
    # DATA QUALITY METRICS
    # --------------------------------------------------

    accepted_records = len(clean_data)
    rejected_records = len(rejected_data)

    total_records = (
        accepted_records + rejected_records
    )

    data_quality = (
        accepted_records / total_records * 100
        if total_records > 0
        else 0
    )

    # --------------------------------------------------
    # BUSINESS METRICS
    # --------------------------------------------------

    total_revenue = clean_data["revenue"].sum()

    total_orders = clean_data["order_id"].nunique()

    total_quantity = clean_data["quantity"].sum()

    # Product summary
    product_summary = (
        clean_data.groupby("product", as_index=False)
        .agg(
            total_quantity=("quantity", "sum"),
            total_revenue=("revenue", "sum")
        )
        .sort_values(
            "total_revenue",
            ascending=False
        )
    )

    total_products = clean_data["product"].nunique()

    top_product = product_summary.iloc[0]["product"]

    # --------------------------------------------------
    # OVERALL SUMMARY
    # --------------------------------------------------

    summary = pd.DataFrame({
        "Metric": [
            "Total Records",
            "Accepted Records",
            "Rejected Records",
            "Data Quality %",
            "Total Revenue",
            "Total Orders",
            "Total Quantity Sold",
            "Unique Products"
        ],
        "Value": [
            total_records,
            accepted_records,
            rejected_records,
            round(data_quality, 2),
            total_revenue,
            total_orders,
            total_quantity,
            total_products
        ]
    })

    # --------------------------------------------------
    # REGION SUMMARY
    # --------------------------------------------------

    region_summary = (
        clean_data.groupby("region", as_index=False)
        .agg(
            total_orders=("order_id", "nunique"),
            total_revenue=("revenue", "sum")
        )
        .sort_values(
            "total_revenue",
            ascending=False
        )
    )

    # --------------------------------------------------
    # MONTHLY SUMMARY
    # --------------------------------------------------

    monthly_summary = (
        clean_data.groupby("month", as_index=False)
        .agg(
            total_orders=("order_id", "nunique"),
            total_revenue=("revenue", "sum")
        )
        .sort_values("month")
    )

    # --------------------------------------------------
    # WRITE EXCEL REPORT
    # --------------------------------------------------

    with pd.ExcelWriter(
        report_file,
        engine="openpyxl"
    ) as writer:

        # Existing sheets
        summary.to_excel(
            writer,
            sheet_name="Summary",
            index=False
        )

        clean_data.to_excel(
            writer,
            sheet_name="Cleaned Sales",
            index=False
        )

        product_summary.to_excel(
            writer,
            sheet_name="Product Summary",
            index=False
        )

        region_summary.to_excel(
            writer,
            sheet_name="Region Summary",
            index=False
        )

        monthly_summary.to_excel(
            writer,
            sheet_name="Monthly Summary",
            index=False
        )

        # New rejected records sheet
        if rejected_data.empty:

            rejected_columns = [
                "order_id",
                "order_date",
                "product",
                "region",
                "quantity",
                "unit_price",
                "rejection_reason"
            ]

            rejected_data = pd.DataFrame(
                columns=rejected_columns
            )

        rejected_data.to_excel(
            writer,
            sheet_name="Rejected Records",
            index=False
        )

        workbook = writer.book

        # Format worksheets
        for worksheet in workbook.worksheets:

            format_worksheet(worksheet)

        # Highlight rejection reasons
        rejected_sheet = workbook["Rejected Records"]

        if "rejection_reason" in rejected_data.columns:

            reason_column = (
                rejected_data.columns.get_loc(
                    "rejection_reason"
                ) + 1
            )

            for row in range(
                2,
                rejected_sheet.max_row + 1
            ):

                rejected_sheet.cell(
                    row=row,
                    column=reason_column
                ).font = Font(
                    color=RED,
                    bold=True
                )

        # Format data quality percentage in Summary
        summary_sheet = workbook["Summary"]

        for row in range(2, summary_sheet.max_row + 1):

            if summary_sheet.cell(row, 1).value == "Data Quality %":

                summary_sheet.cell(
                    row,
                    2
                ).number_format = '0.00"%"'

        # Add dashboard
        create_dashboard(
            workbook,
            total_revenue,
            total_orders,
            total_quantity,
            top_product,
            accepted_records,
            rejected_records,
            total_records
        )

    print(
        f"Dashboard and report generated successfully: {report_file}"
    )

    return str(report_file)
