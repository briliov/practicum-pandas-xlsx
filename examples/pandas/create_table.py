"""Create a basic DataFrame from a dictionary and export it to Excel."""

import pandas as pd

data = {
    'Name': ['Anna', 'Boris', 'Viktor'],
    'Age': [25, 30, 35],
    'City': ['Moscow', 'Saint Petersburg', 'Kazan'],
}

df = pd.DataFrame(data)

# Save to Excel
df.to_excel('employees.xlsx', index=False)
