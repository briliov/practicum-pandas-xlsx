"""Export a Pandas DataFrame and apply native XlsxWriter styles with type annotations."""

import pandas as pd
from xlsxwriter.format import Format
from xlsxwriter.workbook import Workbook
from xlsxwriter.worksheet import Worksheet

names: list[str] = ['Anna', 'Boris']
salaries: list[int] = [80000, 120000]

df: pd.DataFrame = pd.DataFrame({'Name': names, 'Salary': salaries})

with pd.ExcelWriter(
    'annotated_xlsxwriter.xlsx', engine='xlsxwriter'
) as writer:
    df.to_excel(writer, sheet_name='Employees', index=False)

    # Explicit type annotations for native xlsxwriter objects
    workbook: Workbook = writer.book
    worksheet: Worksheet = writer.sheets['Employees']

    header_fmt: Format = workbook.add_format(
        {'bold': True, 'bg_color': '#D9E1F2'}
    )
    money_fmt: Format = workbook.add_format({'num_format': '#,##0'})

    for col_idx, title in enumerate(df.columns):
        worksheet.write(0, col_idx, title, header_fmt)

    worksheet.set_column('A:A', 15)
    worksheet.set_column('B:B', 15, money_fmt)

print('File annotated_xlsxwriter.xlsx created successfully!')
