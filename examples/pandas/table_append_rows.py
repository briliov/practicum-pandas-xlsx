"""Append single and multiple rows to a DataFrame using concat and loc."""

import pandas as pd

# Read the existing file (columns: Name, Age, City)
df = pd.read_excel('employees.xlsx')

print('Initial data:')
print(df)

# Method 1: Create a new single-row DataFrame and append via concat()
new_row = pd.DataFrame([['Gleb', 28, 'Novosibirsk']], columns=df.columns)
df = pd.concat([df, new_row], ignore_index=True)

print('After adding Gleb:')
print(df)

# Method 2: Append a single row via loc[len(df)]
df.loc[len(df)] = pd.Series(['Daria', 26, 'Yekaterinburg'], index=df.columns)

print('After adding Daria:')
print(df)

# Method 3: Append multiple rows at once from a list of lists
new_employees = pd.DataFrame(
    [
        ['Igor', 33, 'Samara'],
        ['Olga', 29, 'Rostov'],
    ],
    columns=df.columns,
)
df = pd.concat([df, new_employees], ignore_index=True)

# Method 4 (from lesson notes): Append from a list of dicts (great for JSON)
json_like_data = [
    {'Name': 'Sergey', 'Age': 31, 'City': 'Ufa'},
    {'Name': 'Alina', 'Age': 24, 'City': 'Perm'},
]
df = pd.concat([df, pd.DataFrame(json_like_data)], ignore_index=True)

print('After adding multiple employees:')
print(df)

# Save the extended table
df.to_excel('employees_extended.xlsx', index=False)
print('File employees_extended.xlsx saved successfully!')
