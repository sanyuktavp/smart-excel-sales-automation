
from pathlib import Path

import pandas as pd

from openpyxl.styles import (
    Font,
    PatternFill,
    Alignment,
    Border,
    Side
)
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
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
    for row in worksheet.iter_rows(
        min_row=2
    ):

        for cell in row:

            if cell.column == 1:
                continue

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
    number_format="General"
):

    # KPI heading
    worksheet.merge_cells(
        start_row=4,
        start_column=start_col,
        end_row=4,
        end_column=end_col
    )

    heading = worksheet.cell(
        row=4,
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
        start_row=5,
        start_column=start_col,
        end_row=6,
        end_column=end_col
    )

    value_cell = worksheet.cell(
        row=5,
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
    top_product
):

    dashboard = workbook.create_sheet(
        "Dashboard",
        0
    )

    dashboard.sheet_view.showGridLines = False
    dashboard.sheet_view.showPageBreaks = False

    # Set column widths
    for column in range(1, 16):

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

    # KPI cards
    create_kpi_card(
        dashboard,
        1, 3,
        "TOTAL REVENUE",
        total_revenue,
        '₹#,##0.00'
    )

    create_kpi_card(
        dashboard,
        4, 6,
        "TOTAL ORDERS",
        total_orders,
        '#,##0'
    )

    create_kpi_card(
        dashboard,
        7, 9,
        "QUANTITY SOLD",
        total_quantity,
        '#,##0'
    )

    create_kpi_card(
        dashboard,
        10, 14,
        "TOP PRODUCT",
        top_product
    )

    dashboard.row_dimensions[4].height = 25
    dashboard.row_dimensions[5].height = 30
    dashboard.row_dimensions[6].height = 30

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
        "A9"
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
        "H9"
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
        "H25"
    )

    # Dashboard footer
    dashboard.merge_cells("H25:N25")

    dashboard["H25"] = (
        "Generated automatically by Smart Excel Sales Automation System"
    )

    dashboard["H25"].font = Font(
        italic=True,
        color=DARK_GREY,
        size=10
    )

    dashboard["H25"].alignment = Alignment(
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
    df: pd.DataFrame,
    output_folder: str
):

    if df.empty:
        raise ValueError(
            "Cannot generate report from empty sales data."
        )

    output_path = Path(output_folder)

    output_path.mkdir(
        parents=True,
        exist_ok=True
    )

    report_file = (
        output_path / "Sales_Automation_Report.xlsx"
    )

    # --------------------------------------------------
    # BUSINESS METRICS
    # --------------------------------------------------

    total_revenue = df["revenue"].sum()

    total_orders = df["order_id"].nunique()

    total_quantity = df["quantity"].sum()

    # Product summary
    product_summary = (
        df.groupby("product", as_index=False)
        .agg(
            total_quantity=("quantity", "sum"),
            total_revenue=("revenue", "sum")
        )
        .sort_values(
            "total_revenue",
            ascending=False
        )
    )

    total_products = df["product"].nunique()

    top_product = product_summary.iloc[0]["product"]

    # Overall summary
    summary = pd.DataFrame({
        "Metric": [
            "Total Revenue",
            "Total Orders",
            "Total Quantity Sold",
            "Unique Products"
        ],
        "Value": [
            total_revenue,
            total_orders,
            total_quantity,
            total_products
        ]
    })

    # Region summary
    region_summary = (
        df.groupby("region", as_index=False)
        .agg(
            total_orders=("order_id", "nunique"),
            total_revenue=("revenue", "sum")
        )
        .sort_values(
            "total_revenue",
            ascending=False
        )
    )

    # Monthly summary
    monthly_summary = (
        df.groupby("month", as_index=False)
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

        summary.to_excel(
            writer,
            sheet_name="Summary",
            index=False
        )

        df.to_excel(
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

        workbook = writer.book

        # Format existing worksheets
        for worksheet in workbook.worksheets:

            format_worksheet(worksheet)

        # Add actual dashboard
        create_dashboard(
            workbook,
            total_revenue,
            total_orders,
            total_quantity,
            top_product
        )

    print(
        f"Dashboard and report generated successfully: {report_file}"
    )

    return report_file
