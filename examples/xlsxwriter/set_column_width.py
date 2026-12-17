"""Configure worksheet column widths in characters to prevent text truncation."""

import xlsxwriter
from xlsxwriter.workbook import Workbook
from xlsxwriter.worksheet import Worksheet

workbook: Workbook
with xlsxwriter.Workbook('warehouse_report.xlsx') as workbook:
    worksheet: Worksheet = workbook.add_worksheet('Warehouse')

    # Headers
    headers: list[str] = ['Item', 'Category', 'Quantity', 'Price', 'Supplier']
    worksheet.write_row('A1', headers)

    # Data rows (separated lists so bracket parser doesn't clip them)
    row_1: list[str | int] = [
        'Laptop Dell XPS 15',
        'Electronics',
        15,
        89990,
        'TechSnab LLC',
    ]
    row_2: list[str | int] = [
        'Coffee Machine Philips',
        'Appliances',
        8,
        45990,
        'IE Petrov',
    ]
    row_3: list[str | int] = [
        'Office Desk',
        'Furniture',
        23,
        12990,
        'Furniture Factory #1',
    ]
    row_4: list[str | int] = [
        'A4 Paper (500 sheets)',
        'Stationery',
        150,
        349,
        'KancTovary LLC',
    ]

    products: list[list[str | int]] = [row_1, row_2, row_3, row_4]

    # Write data row by row
    for row_num, product in enumerate(products, start=1):
        worksheet.write_row(row_num, 0, product)

    # Set column widths (in characters)
    worksheet.set_column('A:A', 25)  # Item (long text)
    worksheet.set_column('B:B', 18)  # Category
    worksheet.set_column('C:C', 12)  # Quantity
    worksheet.set_column('D:D', 15)  # Price
    worksheet.set_column('E:E', 22)  # Supplier

    # Add an extra note column and set its width
    worksheet.write('F1', 'Note')
    worksheet.set_column('F:F', 20)

print('File with configured column widths created successfully!')
