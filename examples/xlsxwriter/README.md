# XlsxWriter Practice Cheat Sheet

A practical reference for automated Excel report generation, styling, and data visualization using **XlsxWriter**, based on the practice scripts in this repository.

---

## 1. Why XlsxWriter & Common Use Cases

**XlsxWriter** is a high-speed, write-only Python library for creating `.xlsx` files from scratch with rich formatting, Excel formulas, and native charts.

### Core Use Cases
* **Automated Business Reporting.** Generating daily/weekly executive reports with styled headers, currency formatting, summary totals, and charts.
* **Backend File Exports (`io.BytesIO`).** Building `.xlsx` documents directly in RAM without touching the disk to serve instant downloads via web APIs (FastAPI/Django) or email/bot attachments.
* **Presentation Layer for Pandas.** Acting as the styling engine behind `pd.ExcelWriter(..., engine='xlsxwriter')` to turn raw `DataFrame` outputs into readable deliverables.

---

## 2. Core Working Principles

1. **Write-Only Stream Architecture.** Unlike `openpyxl`, `xlsxwriter` cannot open or modify existing `.xlsx` files. It streams XML tags sequentially and compiles the archive only when `workbook.close()` (or exiting a `with` block) is triggered.
2. **Two-Level Object Hierarchy.**
   * **Workbook Level (`workbook` — Shared Resources).** Styles (`add_format`) and charts (`add_chart`) are registered once at the workbook level (Flyweight pattern) and reused across sheets to keep the XML archive lightweight.
   * **Worksheet Level (`worksheet` — Free Canvas).** Unlike Pandas' strict rectangular schema, a worksheet is an unrestricted 2D coordinate grid where titles, tables, totals, and charts can be placed anywhere.
3. **Dual Coordinate Systems.** Supports both human-readable Excel A1 notation (`'B3'`) and zero-based `(row, col)` indices (`(2, 1)`). Pythonic zero-based lists `[sheet, first_row, first_col, last_row, last_col]` are preferred for dynamic chart ranges.
4. **Live Formulas & Charts.** `xlsxwriter` writes native Excel XML instructions rather than static images or hardcoded strings, meaning formulas (`=SUM(...)`) and charts dynamically recalculate if a user edits cell values in Excel.
5. **Static Typing (`mypy` & Pylance).** Since `xlsxwriter` lacks official `typeshed` stubs, `ignore_missing_imports = true` is configured in `pyproject.toml`, and `typing.cast()` is used to narrow chart subclasses (`ChartColumn`, `ChartLine`, `ChartPie`).

---

## 3. Core Methods (Grouped)

<details>
<summary><b>1. Workbook & Worksheet Lifecycle</b></summary>
<br>

| Method | Purpose | Key Nuance |
| :--- | :--- | :--- |
| `with xlsxwriter.Workbook('out.xlsx') as wb:` | Create workbook safely via context manager | Automatically calls `wb.close()` to compile the `.xlsx` archive even on exceptions |
| `ws = wb.add_worksheet('Report')` | Add a new worksheet | Sheet names must be unique, max 31 chars, without `\ / ? * :` |
| `pd.ExcelWriter('out.xlsx', engine='xlsxwriter')` | Integrate with Pandas | Exposes native `writer.book` and `writer.sheets['Name']` after `.to_excel()` |

</details>

<details>
<summary><b>2. Writing Data & Formulas</b></summary>
<br>

| Method | Purpose | Key Nuance |
| :--- | :--- | :--- |
| `ws.write(row, col, val, fmt)` / `ws.write('A1', val)` | Write a single value to a cell | Cell-level format overrides row and column formats |
| `ws.write_row(row, col, list_data, fmt)` | Write a list left-to-right | Ideal for writing table headers in a single call without loops |
| `ws.write_column(row, col, list_data, fmt)` | Write a list top-to-bottom | Ideal for writing column arrays sequentially |
| `ws.write_formula(row, col, '=SUM(D2:D6)', fmt)` | Insert a native Excel formula | Always use English Excel function names (`SUM`, `AVERAGE`, `IF`) |

</details>

<details>
<summary><b>3. Formatting & Layout</b></summary>
<br>

| Method | Purpose | Key Nuance |
| :--- | :--- | :--- |
| `fmt = wb.add_format({'bold': True, ...})` | Register a reusable cell style | Always define formats **before** data loops to avoid duplicating XML styles |
| `ws.set_column('A:A', 20, fmt)` | Set column width (in chars) and default format | Pass `None` as width to apply formatting without changing default width |
| `ws.set_row(0, 24, fmt)` | Set row height (in points) and default format | Useful for giving header rows extra vertical breathing room |

</details>

<details>
<summary><b>4. Charts & Visualization</b></summary>
<br>

| Method | Purpose | Key Nuance |
| :--- | :--- | :--- |
| `chart = wb.add_chart({'type': 'column'})` | Create a chart object on the workbook | Supported types: `'column'`, `'bar'`, `'line'`, `'pie'`, `'area'`, `'scatter'` |
| `chart.add_series({...})` | Bind data ranges (`name`, `categories`, `values`) | Call multiple times on the same chart to compare multiple data series |
| `primary_chart.combine(secondary_chart)` | Merge two chart types (e.g., column + line) | Required for true combo charts; `'type'` inside `add_series` is ignored |
| `chart.set_title(...)` / `set_x_axis(...)` / `set_y_axis(...)` | Configure chart titles and axis labels | Pie charts do not use axes; configure `data_labels` and `set_legend` instead |
| `ws.insert_chart('D2', chart)` | Place the configured chart onto a worksheet | Anchors the top-left corner of the chart to the target cell |

</details>

---

## 4. Practice Examples in Repository (`examples/xlsxwriter/`)

1. **`create_workbook.py`** — initializing a workbook, adding a default worksheet, and saving via `.close()`.
2. **`context_manager.py`** — safe workbook creation using the `with` statement.
3. **`write_cells.py`** — writing cell values using both Excel A1 notation and zero-based `(row, col)` indices.
4. **`write_rows_columns.py`** — bulk writing headers and data columns via `.write_row()` and `.write_column()`.
5. **`pandas_xlsxwriter_annotated.py`** — bridging Pandas `DataFrame` exports with native `xlsxwriter` formatting using strict type annotations.
6. **`set_column_width.py`** — configuring column widths in characters to prevent text truncation.
7. **`format_sales_report.py`** — full business report with HEX colors, borders, number formats, conditional Python highlighting, and `=SUM()` formulas.
8. **`create_column_chart.py`** — dynamic column chart using zero-based Python coordinate lists.
9. **`create_line_chart.py`** — line trend chart with custom stroke width and circular data markers.
10. **`create_multi_series_chart.py`** — comparing two product series side by side on a single column chart.
11. **`create_pie_chart.py`** — pie chart displaying values, automatic percentages, category labels, and a right-aligned legend.
12. **`create_combo_chart.py`** — true combination chart merging actual sales columns with a dashed target line via `.combine()`.

---

## 5. Running Examples

```bash
# Activate virtual environment
source .venv/bin/activate

# Run any example script from the project root
python examples/xlsxwriter/format_sales_report.py
python examples/xlsxwriter/create_combo_chart.py
```
