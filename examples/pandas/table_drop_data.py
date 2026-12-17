"""Remove columns and rows in Pandas 3.1+ and filter records with boolean masks."""

import pandas as pd

# Read the updated file
df = pd.read_excel('employees_updated.xlsx')

print('Initial data:')
print(df)

# --- OLD WAY (Deprecated in Pandas 3.1+, emits Pandas4Warning) ---
# Modifies via inplace=True and requires axis=1 for columns
df_old = df.copy()
df_old.drop('Category', axis=1, inplace=True)
df_old.drop(['Gender', 'Age_group'], axis=1, inplace=True)
df_old.drop(1, inplace=True)

# --- NEW WAY (Modern standard in Pandas 3.1+, no warnings) ---
# Reassigns the result and uses explicit 'columns' / 'index' arguments
df_new = df.copy()
df_new = df_new.drop(columns='Category')
df_new = df_new.drop(columns=['Gender', 'Age_group'])
df_new = df_new.drop(index=1)

# Even cleaner: chain all drops in a single step
df_chained = df.drop(columns=['Category', 'Gender', 'Age_group']).drop(index=1)

print('Result (modern way):')
print(df_chained)
