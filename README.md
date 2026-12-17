# Python Analytics & Excel Automation Practice

A structured practice repository covering in-memory tabular data manipulation with **Pandas (3.1+)** and automated Excel report generation, styling, and visualization using **XlsxWriter** and **OpenPyXL**.

---

## Repository Structure

```text
practicum-python-analytics-practice/
├── examples/
│   ├── pandas/                             # Tabular data manipulation, filtering & cleaning
│   │   ├── create_table.py
│   │   ├── create_table_sheets.py
│   │   ├── table_insert_data.py
│   │   ├── table_rename_columns.py
│   │   ├── table_drop_data.py
│   │   ├── table_append_rows.py
│   │   └── README.md                       # Pandas 3.1+ cheat sheet
│   └── xlsxwriter/                         # Excel report styling, formulas & charts
│       ├── create_workbook.py
│       ├── context_manager.py
│       ├── write_cells.py
│       ├── write_rows_columns.py
│       ├── pandas_xlsxwriter_annotated.py
│       ├── set_column_width.py
│       ├── format_sales_report.py
│       ├── create_column_chart.py
│       ├── create_line_chart.py
│       ├── create_multi_series_chart.py
│       ├── create_pie_chart.py
│       ├── create_combo_chart.py
│       ├── pandas_xlsxwriter_pipeline.py
│       └── README.md                       # XlsxWriter cheat sheet
├── pyproject.toml                          # Python 3.13 & mypy configuration
├── requirements.txt                        # Pinned project dependencies
└── README.md
```

---

## Modules Overview

### 1. [`examples/pandas/`](examples/pandas/README.md) — Data Manipulation & Cleaning
* **Purpose.** High-speed in-memory data processing, type enforcement, filtering, and ETL transformations following modern **Pandas 3.1+ (Copy-on-Write)** conventions (no `inplace=True`, functional `.assign()`, explicit `columns=`/`index=` arguments).
* **Core Covered Topics.** `DataFrame` & `Series` architecture, multi-sheet Excel exports, column insertion (`.insert()`, `.apply()`, `.assign()`), index-safe row concatenation (`pd.concat`), boolean mask filtering, and strict `mypy` typing with `pandas-stubs`.

### 2. [`examples/xlsxwriter/`](examples/xlsxwriter/README.md) — Excel Report Automation & Visualization
* **Purpose.** Write-only XML stream generation for building formatted executive reports, dynamic formulas, and native Excel charts from scratch or on top of Pandas exports.
* **Core Covered Topics.** Two-level object model (`Workbook` shared resources vs. `Worksheet` free canvas), Flyweight style reuse (`add_format`), column/row layout (`set_column`, `set_row`), live formulas (`=SUM(...)`), native charts (`ChartColumn`, `ChartLine`, `ChartPie`, `.combine()`), and `pd.ExcelWriter` adapter integration.

---

## Architecture: How the Stack Fits Together

| Layer | Tool | Role in Pipeline | Key Strength |
| :--- | :--- | :--- | :--- |
| **1. Input / Modification** | `OpenPyXL` | Read existing `.xlsx` files or append sheets (`mode='a'`) | Full read/write DOM access to existing workbooks |
| **2. Processing & Logic** | `Pandas` | Clean, filter, join, and aggregate tabular data in RAM | Fast vectorized calculations; strict rectangular schema |
| **3. Output & Styling** | `XlsxWriter` | Generate new styled reports, formulas, and charts (`io.BytesIO` / disk) | High-speed write-only XML streaming; rich visual API |

---

## Setup & Execution

```bash
# 1. Create and activate virtual environment
python3 -m venv .venv
source .venv/bin/activate

# 2. Install dependencies
pip install -r requirements.txt

# 3. Run type checks across the repository
mypy examples/

# 4. Run the end-to-end Pandas + XlsxWriter pipeline
python examples/xlsxwriter/pandas_xlsxwriter_pipeline.py
```
