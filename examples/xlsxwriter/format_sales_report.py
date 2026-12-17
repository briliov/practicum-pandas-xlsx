"""Build a formatted sales report with HEX colors, borders, number formats, and SUM formulas."""

import xlsxwriter
from xlsxwriter.format import Format
from xlsxwriter.workbook import Workbook
from xlsxwriter.worksheet import Worksheet

workbook: Workbook
with xlsxwriter.Workbook('sales_report.xlsx') as workbook:
    # === CREATE FORMATS ===
    header_format: Format = workbook.add_format(
        {
            'bold': True,
            'font_name': 'Arial',
            'font_size': 12,
            'font_color': 'white',
            'bg_color': '#4472C4',
            'border': 1,
            'align': 'center',
            'valign': 'vcenter',
        }
    )

    cell_format: Format = workbook.add_format(
        {
            'border': 1,
            'align': 'left',
            'valign': 'vcenter',
        }
    )

    number_format: Format = workbook.add_format(
        {
            'border': 1,
            'num_format': '# ##0.00',
            'align': 'right',
        }
    )

    highlight_text_format: Format = workbook.add_format(
        {
            'border': 1,
            'bg_color': '#FFE699',
            'bold': True,
            'align': 'center',
        }
    )

    highlight_number_format: Format = workbook.add_format(
        {
            'border': 1,
            'bg_color': '#FFE699',
            'bold': True,
            'num_format': '# ##0.00',
            'align': 'right',
        }
    )

    total_format: Format = workbook.add_format(
        {
            'bold': True,
            'border': 1,
            'bg_color': '#D9E1F2',
            'num_format': '# ##0.00',
            'align': 'right',
        }
    )

    # === CREATE WORKSHEET AND WRITE DATA ===
    worksheet: Worksheet = workbook.add_worksheet('Sales')

    headers: list[str] = ['Item', 'Category', 'Price', 'Quantity', 'Total']
    worksheet.write_row(0, 0, headers, header_format)

    row_1: tuple[str, str, int, int] = ('Laptop', 'Electronics', 89990, 5)
    row_2: tuple[str, str, int, int] = ('Mouse', 'Electronics', 1500, 20)
    row_3: tuple[str, str, int, int] = ('Desk', 'Furniture', 12990, 3)
    row_4: tuple[str, str, int, int] = ('Chair', 'Furniture', 4990, 8)
    row_5: tuple[str, str, int, int] = ('Paper', 'Stationery', 349, 50)

    data: list[tuple[str, str, int, int]] = [row_1, row_2, row_3, row_4, row_5]

    for row_num, (item, category, price, quantity) in enumerate(data, start=1):
        excel_row: int = row_num + 1

        item_fmt: Format = (
            highlight_text_format if price > 50000 else cell_format
        )
        price_fmt: Format = (
            highlight_number_format if price > 50000 else number_format
        )

        worksheet.write(row_num, 0, item, item_fmt)
        worksheet.write(row_num, 1, category, cell_format)
        worksheet.write(row_num, 2, price, price_fmt)
        worksheet.write(row_num, 3, quantity, number_format)
        worksheet.write_formula(
            row_num, 4, f'=C{excel_row}*D{excel_row}', number_format
        )

    # Total row
    last_row: int = len(data) + 1
    worksheet.write(last_row, 0, 'TOTAL:', total_format)
    worksheet.write(last_row, 1, '', cell_format)
    worksheet.write(last_row, 2, '', cell_format)
    worksheet.write_formula(last_row, 3, f'=SUM(D2:D{last_row})', total_format)
    worksheet.write_formula(last_row, 4, f'=SUM(E2:E{last_row})', total_format)

    # === CONFIGURE COLUMN WIDTHS & ROW HEIGHT ===
    worksheet.set_column('A:A', 20)
    worksheet.set_column('B:B', 15)
    worksheet.set_column('C:C', 15)
    worksheet.set_column('D:D', 12)
    worksheet.set_column('E:E', 15)
    worksheet.set_row(0, 24)

print('Formatted report created! Open sales_report.xlsx')
