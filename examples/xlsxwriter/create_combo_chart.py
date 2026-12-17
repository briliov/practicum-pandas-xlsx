"""Combine a column chart and a line chart into a single combo chart via combine()."""

from typing import cast

import xlsxwriter
from xlsxwriter.chart_column import ChartColumn
from xlsxwriter.chart_line import ChartLine
from xlsxwriter.workbook import Workbook
from xlsxwriter.worksheet import Worksheet

sheet_name: str = 'Combo'
months: list[str] = ['Jan', 'Feb', 'Mar', 'Apr', 'May']
sales: list[int] = [120, 135, 150, 165, 180]
target: list[int] = [130, 130, 150, 150, 170]

last_row: int = len(months)

workbook: Workbook
with xlsxwriter.Workbook('sales_vs_target.xlsx') as workbook:
    worksheet: Worksheet = workbook.add_worksheet(sheet_name)

    worksheet.write_row(0, 0, ['Month', 'Sales', 'Target'])
    worksheet.write_column(1, 0, months)
    worksheet.write_column(1, 1, sales)
    worksheet.write_column(1, 2, target)

    # 1. Primary chart: Column (Sales)
    column_chart = cast(ChartColumn, workbook.add_chart({'type': 'column'}))
    column_chart.add_series(
        {
            'name': [sheet_name, 0, 1],
            'categories': [sheet_name, 1, 0, last_row, 0],
            'values': [sheet_name, 1, 1, last_row, 1],
            'fill': {'color': '#4472C4'},
        }
    )

    # 2. Secondary chart: Line (Target)
    line_chart = cast(ChartLine, workbook.add_chart({'type': 'line'}))
    line_chart.add_series(
        {
            'name': [sheet_name, 0, 2],
            'categories': [sheet_name, 1, 0, last_row, 0],
            'values': [sheet_name, 1, 2, last_row, 2],
            'line': {'color': '#ED7D31', 'width': 2, 'dash_type': 'dash'},
            'marker': {
                'type': 'circle',
                'size': 5,
                'fill': {'color': '#ED7D31'},
            },
        }
    )

    # 3. Combine line chart into the primary column chart
    column_chart.combine(line_chart)

    column_chart.set_title({'name': 'Sales vs Target'})
    column_chart.set_x_axis({'name': 'Month'})
    column_chart.set_y_axis({'name': 'Thousand RUB'})

    worksheet.insert_chart('E2', column_chart)

print('File with combo chart created successfully!')
