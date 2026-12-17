"""Create and close an XlsxWriter workbook safely using a context manager."""

import xlsxwriter
from xlsxwriter.workbook import Workbook
from xlsxwriter.worksheet import Worksheet

workbook: Workbook
with xlsxwriter.Workbook('safe_report.xlsx') as workbook:
    worksheet: Worksheet = workbook.add_worksheet('Report')
    worksheet.write('A1', 'Data')

# close() is called automatically upon exiting the 'with' block
print('File safe_report.xlsx created and closed safely!')
