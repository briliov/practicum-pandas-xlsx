"""Rename DataFrame columns selectively, by index overwrite, and via string methods."""

import pandas as pd

# Read the existing file with English column names
df = pd.read_excel('employees.xlsx')

print('Initial column names:')
print(df.columns.tolist())

# Method 1: Selective renaming with rename() and inplace=True
df.rename(
    columns={
        'Name': 'Full_Name',
        'Age': 'Years',
        'City': 'Location',
    },
    inplace=True,
)

print('After rename():')
print(df.columns.tolist())

# Method 2: Overwrite all columns with a new list
df.columns = pd.Index(['Name', 'Age', 'City'])

# Method 3: Bulk transformation using string methods (to uppercase)
df.columns = df.columns.str.upper()

print('After converting to uppercase:')
print(df.columns.tolist())

# Save the result
df.to_excel('employees_renamed.xlsx', index=False)
print('File employees_renamed.xlsx saved successfully!')
print(df)
