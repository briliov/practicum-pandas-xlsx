"""Write entire rows and columns in bulk using write_row() and write_column()."""

import xlsxwriter
from xlsxwriter.workbook import Workbook
from xlsxwriter.worksheet import Worksheet

workbook: Workbook = xlsxwriter.Workbook('employees_list.xlsx')
worksheet: Worksheet = workbook.add_worksheet()

# Write headers in a single row (starts at A1 -> B1, C1)
worksheet.write_row('A1', ['Name', 'Age', 'City'])

# Write data by columns (starts at row 2 and goes down)
worksheet.write_column('A2', ['Anna', 'Boris', 'Viktor'])
worksheet.write_column('B2', [25, 30, 35])
worksheet.write_column('C2', ['Moscow', 'Saint Petersburg', 'Kazan'])

workbook.close()
print('File employees_list.xlsx created successfully!')
