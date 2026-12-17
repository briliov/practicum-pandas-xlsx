"""Add and insert new columns into a DataFrame using assignment, insert, apply, and assign."""

import pandas as pd

# Read the previously created file
df = pd.read_excel('employees.xlsx')

print('Initial data:')
print(df)

# Method 1: Simple assignment
df['Age_in_10_years'] = df['Age'] + 10

# Method 2: Column with a single value
df['Category'] = 'Employee'

# Method 3: Insert column in the middle (after 'Name')
df.insert(1, 'Gender', ['F', 'M', 'M'])

# Method 4: Column based on a condition
df['Age_group'] = df['Age'].apply(lambda x: 'Young' if x < 30 else 'Middle')

# Method 5: Create a new DataFrame using assign (functional style)
df_assigned = df.assign(Is_adult=lambda x: x['Age'] >= 18)

print('After adding columns:')
print(df)

# Save to a new file (to avoid overwriting the original)
df.to_excel('employees_updated.xlsx', index=False)

print('File employees_updated.xlsx created successfully!')
