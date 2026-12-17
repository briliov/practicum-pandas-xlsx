# Pandas (3.1+) Practice Cheat Sheet

A practical reference for tabular data manipulation in **Pandas**, based on the practice scripts in this repository.

---

## 1. Why Pandas & Common Use Cases

**Pandas** is a Python library for high-speed in-memory manipulation and analysis of tabular data.

### Core Use Cases
* **Source Unification (ETL Pipelines).** Consolidating raw data from multiple formats (Excel, CSV, JSON, SQL databases) into a unified `DataFrame` structure, cleaning it, and exporting it to a final report or data warehouse.
* **Automated Reporting.** Replacing manual Excel routines with reproducible Python scripts (metric calculations, filtering, table merging).
* **Data Preparation.** Cleaning datasets from missing values and duplicates, enforcing data types, and engineering new features before loading into BI dashboards or ML models.

---

## 2. Core Working Principles

1. **Strict Rectangular Schema (`DataFrame` + `Series`).** A table consists of equal-length columns (`Series`). Internally, each column is stored as a contiguous typed array (backed by NumPy / PyArrow), enabling **vectorized** mathematical and logical operations across the entire column in C without slow Python `for` loops.
2. **Data Separated from Presentation.** Pandas handles values, data types, and table structure in memory. Visual styling (fonts, colors, borders, column widths) is delegated to Excel engines (`openpyxl`, `xlsxwriter`).
3. **Persistent Index Labels.** An index is a persistent row label (identifier), not its physical sequential position from top to bottom. Sorting or filtering moves labels along with their rows until `.reset_index(drop=True)` is called.
4. **Modern Pandas 3.1+ Standard (Copy-on-Write).** The `inplace=True` parameter is deprecated and emits `Pandas4Warning`. Modern code relies on variable reassignment (`df = df.drop(...)`) or method chaining.
5. **Strict Static Typing (`mypy`).** Wrap full column replacement lists in `pd.Index([...])`, and use `pd.Series(..., index=df.columns)` for single-row `.loc` assignments to satisfy `pandas-stubs`.

---

## 3. Core Methods (Grouped)

<details>
<summary><b>1. Input / Output (I/O)</b></summary>
<br>

| Method (Pandas 3.1+) | Purpose | Key Nuance |
| :--- | :--- | :--- |
| `pd.read_excel('file.xlsx')` / `pd.read_csv('file.csv')` | Load file from disk into a `DataFrame` | Converts any tabular source into a unified `DataFrame` object |
| `df.to_excel('out.xlsx', index=False)` | Save table to disk | `index=False` prevents writing index labels as an extra column |
| `with pd.ExcelWriter('report.xlsx') as writer:` | Write multiple sheets to one file | Using `mode='a'` appends/updates a sheet without overwriting others |

</details>

<details>
<summary><b>2. Selection & Filtering</b></summary>
<br>

| Method (Pandas 3.1+) | Purpose | Key Nuance |
| :--- | :--- | :--- |
| `df[mask]` | Filter rows using a boolean mask | Inner conditions build a boolean `Series` stencil; combine conditions with `&` and `\|` in parentheses |
| `df.loc[row_label, col_name]` | Access data by labels and names | Looks up strictly by index labels and column names |
| `df.iloc[row_pos, col_pos]` | Access data by physical coordinates | Looks up by zero-based integer positions, ignoring index labels |

</details>

<details>
<summary><b>3. Adding & Inserting Data</b></summary>
<br>

| Method (Pandas 3.1+) | Purpose | Key Nuance |
| :--- | :--- | :--- |
| `df['New_col'] = ...` | Append a column to the end (right) | Mutates the existing `df` in place |
| `df.insert(loc, 'Col', values)` | Insert a column at an exact position | Inserts at index `loc` and shifts existing columns to the right |
| `df = df.assign(Col=lambda x: ...)` | Create a column in functional style | Does not mutate the original `df`, returns a copy; `x` refers to the current `DataFrame` |
| `df['Col'] = df['Age'].apply(func)` | Apply a Python function row by row | Passes each cell through a function; slower than vectorized operations |
| `df = pd.concat([df, new_df], ignore_index=True)` | Append one or multiple rows to the end | `ignore_index=True` rebuilds sequential indices, preventing duplicate labels |
| `df.loc[len(df)] = ...` | Append a single row to the end | Writes at the next index position; pass `pd.Series` for `mypy` compliance |

</details>

<details>
<summary><b>4. Editing & Cleaning</b></summary>
<br>

| Method (Pandas 3.1+) | Purpose | Key Nuance |
| :--- | :--- | :--- |
| `df = df.rename(columns={'Old': 'New'})` | Selectively rename columns | Renames only the columns specified in the dictionary |
| `df.columns = df.columns.str.upper()` | Bulk transform column headers | Applies string methods across all column names at once |
| `df = df.drop(columns=['Col'])` / `df.drop(index=1)` | Drop columns or rows by labels | Modern replacement for deprecated `inplace=True` and `axis=0/1` |
| `df = df.reset_index(drop=True)` | Reset index labels to `0, 1, 2...` | `drop=True` prevents old labels from turning into a new column |

</details>

---

## 4. Practice Examples in Repository (`examples/pandas/`)

1. **`create_table.py`** — creating a basic `DataFrame` from a dictionary (`Name`, `Age`, `City`) and exporting it to `employees.xlsx` with `index=False`.
2. **`create_table_sheets.py`** — building multiple tables and writing them to separate worksheets in a single Excel workbook via `pd.ExcelWriter`.
3. **`table_insert_data.py`** — 5 ways to add columns: direct calculation assignment, constant assignment, mid-table insertion via `.insert()`, row-wise categorization via `.apply()`, and functional creation via `.assign()`.
4. **`table_rename_columns.py`** — three ways to rename headers: selective `.rename()`, full overwrite via `pd.Index()`, and bulk uppercase conversion via `.str.upper()`.
5. **`table_drop_data.py`** — comparing legacy (`inplace=True`, `axis=1`) vs. modern (`columns=`, `index=`) column and row removal, plus boolean mask filtering.
6. **`table_append_rows.py`** — extending a table with new records: single-row append via `pd.concat()`, single-row append via `.loc[len(df)]`, and bulk appending from a list of lists and a list of dictionaries (JSON/API format).

---

## 5. Running Examples

```bash
# Activate virtual environment
source .venv/bin/activate

# Run the Pandas script pipeline sequentially from the project root
python examples/pandas/create_table.py && \
python examples/pandas/table_insert_data.py && \
python examples/pandas/table_rename_columns.py && \
python examples/pandas/table_drop_data.py && \
python examples/pandas/table_append_rows.py
```
