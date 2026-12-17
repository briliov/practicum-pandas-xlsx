"""Write multiple DataFrames to separate Excel worksheets using ExcelWriter."""

import pandas as pd

# Create several tables
employees = pd.DataFrame(
    {
        'Name': ['Anna', 'Boris', 'Viktor'],
        'Department': ['Analytics', 'Development', 'Testing'],
    }
)

departments = pd.DataFrame(
    {'Department': ['Analytics', 'Development', 'Testing'], 'Floor': [3, 5, 4]}
)

salaries = pd.DataFrame(
    {'Name': ['Anna', 'Boris', 'Viktor'], 'Salary': [80000, 120000, 60000]}
)

# Save all tables to separate sheets
with pd.ExcelWriter('report.xlsx') as writer:
    employees.to_excel(writer, sheet_name='Employees', index=False)
    departments.to_excel(writer, sheet_name='Departments', index=False)
    salaries.to_excel(writer, sheet_name='Salaries', index=False)
