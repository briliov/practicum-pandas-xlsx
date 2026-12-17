"""Compare multiple data series side by side on a single column chart."""

from typing import cast

import xlsxwriter
from xlsxwriter.chart_column import ChartColumn
from xlsxwriter.workbook import Workbook
from xlsxwriter.worksheet import Worksheet

sheet_name: str = 'Comparison'
months: list[str] = ['January', 'February', 'March', 'April', 'May']
product_a: list[int] = [120, 135, 140, 155, 170]
product_b: list[int] = [80, 95, 110, 125, 140]

last_row: int = len(months)

workbook: Workbook
with xlsxwriter.Workbook('sales_comparison.xlsx') as workbook:
    worksheet: Worksheet = workbook.add_worksheet(sheet_name)

    # Write headers and columns
    worksheet.write_row(0, 0, ['Month', 'Product A', 'Product B'])
    worksheet.write_column(1, 0, months)
    worksheet.write_column(1, 1, product_a)
    worksheet.write_column(1, 2, product_b)

    chart = cast(ChartColumn, workbook.add_chart({'type': 'column'}))

    # Series 1: Product A (column index 1)
    chart.add_series(
        {
            'name': [sheet_name, 0, 1],
            'categories': [sheet_name, 1, 0, last_row, 0],
            'values': [sheet_name, 1, 1, last_row, 1],
            'fill': {'color': '#4472C4'},
        }
    )

    # Series 2: Product B (column index 2)
    chart.add_series(
        {
            'name': [sheet_name, 0, 2],
            'categories': [sheet_name, 1, 0, last_row, 0],
            'values': [sheet_name, 1, 2, last_row, 2],
            'fill': {'color': '#ED7D31'},
        }
    )

    chart.set_title({'name': 'Sales Comparison'})
    chart.set_x_axis({'name': 'Month'})
    chart.set_y_axis({'name': 'Thousand RUB'})

    worksheet.insert_chart('E2', chart)

print('File with multi-series chart created successfully!')
