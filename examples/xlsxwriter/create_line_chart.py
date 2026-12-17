"""Create a line trend chart with custom line styling and circular data markers."""

from typing import cast

import xlsxwriter
from xlsxwriter.chart_line import ChartLine
from xlsxwriter.workbook import Workbook
from xlsxwriter.worksheet import Worksheet

sheet_name: str = 'Dynamics'
months: list[str] = [
    'Jan',
    'Feb',
    'Mar',
    'Apr',
    'May',
    'Jun',
    'Jul',
    'Aug',
    'Sep',
    'Oct',
    'Nov',
    'Dec',
]
visitors: list[int] = [
    95,
    102,
    110,
    118,
    125,
    132,
    145,
    150,
    148,
    142,
    138,
    135,
]

last_row: int = len(months)

workbook: Workbook
with xlsxwriter.Workbook('traffic_trend.xlsx') as workbook:
    worksheet: Worksheet = workbook.add_worksheet(sheet_name)

    worksheet.write_row(0, 0, ['Month', 'Visitors'])
    worksheet.write_column(1, 0, months)
    worksheet.write_column(1, 1, visitors)

    # Create a line chart with explicit type narrowing for Pylance
    chart = cast(ChartLine, workbook.add_chart({'type': 'line'}))

    # Configure series with line styling and data point markers
    chart.add_series(
        {
            'name': [sheet_name, 0, 1],
            'categories': [sheet_name, 1, 0, last_row, 0],
            'values': [sheet_name, 1, 1, last_row, 1],
            'line': {'color': '#4472C4', 'width': 2},
            'marker': {
                'type': 'circle',
                'size': 6,
                'fill': {'color': '#4472C4'},
            },
        }
    )

    chart.set_title({'name': 'Traffic Dynamics'})
    chart.set_x_axis({'name': 'Month'})
    chart.set_y_axis({'name': 'Visitors'})

    worksheet.insert_chart('D2', chart)

print('File with line chart created successfully!')
