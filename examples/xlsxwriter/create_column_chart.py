"""Generate a dynamic column chart using zero-based Python coordinate lists."""

import xlsxwriter
from xlsxwriter.chart_column import ChartColumn
from xlsxwriter.workbook import Workbook
from xlsxwriter.worksheet import Worksheet

sheet_name: str = 'Report'
months: list[str] = ['January', 'February', 'March', 'April', 'May']
sales: list[int] = [120, 135, 150, 165, 180]

# Dynamic last row index (header is row 0, data starts at row 1)
last_row: int = len(months)

workbook: Workbook
with xlsxwriter.Workbook('sales_chart.xlsx') as workbook:
    worksheet: Worksheet = workbook.add_worksheet(sheet_name)

    worksheet.write_row(0, 0, ['Month', 'Sales, k RUB'])
    worksheet.write_column(1, 0, months)
    worksheet.write_column(1, 1, sales)

    chart: ChartColumn = workbook.add_chart({'type': 'column'})  # type: ignore[assignment]

    # Pythonic coordinate lists: [sheet, first_row, first_col, last_row, last_col]
    chart.add_series(
        {
            'name': [sheet_name, 0, 1],
            'categories': [sheet_name, 1, 0, last_row, 0],
            'values': [sheet_name, 1, 1, last_row, 1],
        }
    )

    chart.set_title({'name': 'Sales Dynamics'})
    chart.set_x_axis({'name': 'Month'})
    chart.set_y_axis({'name': 'Thousand RUB'})

    worksheet.insert_chart('D2', chart)

print('File with dynamic chart created successfully!')
