"""Write cell values using both Excel A1 notation and zero-based (row, col) indices."""

import xlsxwriter

# Create workbook and worksheet
workbook = xlsxwriter.Workbook('with_data.xlsx')
worksheet = workbook.add_worksheet()

# Method 1: Write data using Excel-style addresses (A1 notation)
worksheet.write('A1', 'Name')
worksheet.write('B1', 'Age')
worksheet.write('A2', 'Anna')
worksheet.write('B2', 25)

# Method 2: Write data using zero-based (row, col) indices
worksheet.write(2, 0, 'Boris')  # row 2, col 0 = A3
worksheet.write(2, 1, 30)  # row 2, col 1 = B3

# Close and save the file
workbook.close()

print('File with_data.xlsx created successfully!')
