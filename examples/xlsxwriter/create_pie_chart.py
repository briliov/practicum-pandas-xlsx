"""Build a pie chart with values, automatic percentages, category labels, and a legend."""

from typing import cast

import xlsxwriter
from xlsxwriter.chart_pie import ChartPie
from xlsxwriter.workbook import Workbook
from xlsxwriter.worksheet import Worksheet

sheet_name: str = 'Structure'
categories: list[str] = [
    'Electronics',
    'Furniture',
    'Clothing',
    'Books',
    'Other',
]
values: list[int] = [450, 280, 320, 180, 70]

last_row: int = len(categories)

workbook: Workbook
with xlsxwriter.Workbook('sales_shares.xlsx') as workbook:
    worksheet: Worksheet = workbook.add_worksheet(sheet_name)

    worksheet.write_row(0, 0, ['Category', 'Sales, k RUB'])
    worksheet.write_column(1, 0, categories)
    worksheet.write_column(1, 1, values)

    # Create a pie chart with explicit type narrowing
    chart = cast(ChartPie, workbook.add_chart({'type': 'pie'}))

    # Bind data series and configure data labels on pie slices
    chart.add_series(
        {
            'name': 'Sales Structure',
            'categories': [sheet_name, 1, 0, last_row, 0],
            'values': [sheet_name, 1, 1, last_row, 1],
            'data_labels': {
                'value': True,
                'percentage': True,
                'category': True,
            },
        }
    )

    chart.set_title({'name': 'Sales Structure by Category'})
    chart.set_legend({'position': 'right'})

    worksheet.insert_chart('D2', chart)

print('File with pie chart created successfully!')
