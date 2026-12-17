"""Initialize a new Excel workbook, add a worksheet, and save it via close()."""

import xlsxwriter

# Create a new workbook (file)
workbook = xlsxwriter.Workbook('first_file.xlsx')

# Add a new worksheet
worksheet = workbook.add_worksheet()

# Close and save the file
workbook.close()

print('File first_file.xlsx created successfully!')
