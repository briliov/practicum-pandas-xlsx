"""Build a complete Pandas + XlsxWriter pipeline with computed columns and formatting."""

import pandas as pd
from xlsxwriter.format import Format
from xlsxwriter.workbook import Workbook
from xlsxwriter.worksheet import Worksheet

# 1. Prepare data and compute metrics in Pandas
items: list[str] = ['Laptop', 'Mouse', 'Desk', 'Chair', 'Paper']
categories: list[str] = [
    'Electronics',
    'Electronics',
    'Furniture',
    'Furniture',
    'Stationery',
]
prices: list[int] = [89990, 1500, 12990, 4990, 349]
quantities: list[int] = [5, 20, 3, 8, 50]

df: pd.DataFrame = pd.DataFrame(
    {
        'Item': items,
        'Category': categories,
        'Price': prices,
        'Quantity': quantities,
    }
)
df['Total'] = df['Price'] * df['Quantity']

# 2. Export via ExcelWriter and apply XlsxWriter presentation styles
with pd.ExcelWriter('sales_pipeline.xlsx', engine='xlsxwriter') as writer:
    df.to_excel(writer, sheet_name='Report', index=False)

    workbook: Workbook = writer.book
    worksheet: Worksheet = writer.sheets['Report']

    header_format: Format = workbook.add_format(
        {
            'bold': True,
            'bg_color': '#4472C4',
            'font_color': 'white',
            'border': 1,
            'align': 'center',
            'valign': 'vcenter',
        }
    )
    text_format: Format = workbook.add_format(
        {
            'border': 1,
            'align': 'left',
            'valign': 'vcenter',
        }
    )
    money_format: Format = workbook.add_format(
        {
            'border': 1,
            'num_format': '# ##0 ₽',
            'align': 'right',
            'valign': 'vcenter',
        }
    )
    int_format: Format = workbook.add_format(
        {
            'border': 1,
            'num_format': '# ##0',
            'align': 'right',
            'valign': 'vcenter',
        }
    )

    # Overwrite default Pandas headers to apply custom header style
    for col_num, col_name in enumerate(df.columns):
        worksheet.write(0, col_num, col_name, header_format)

    # Configure column widths and data formats
    worksheet.set_column('A:A', 20, text_format)
    worksheet.set_column('B:B', 18, text_format)
    worksheet.set_column('C:C', 14, money_format)
    worksheet.set_column('D:D', 12, int_format)
    worksheet.set_column('E:E', 16, money_format)

print('File sales_pipeline.xlsx created successfully!')
