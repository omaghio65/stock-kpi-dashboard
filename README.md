# Stock KPI Dashboard: messy stock CSV → Excel dashboard

**Problem:** a small shop exports its stock list from the till as a CSV. The file is messy, and nobody can say quickly what the stock is worth, what is running low, or how stock is split across locations.

**Result:** one Excel workbook with stock value, low-stock and out-of-stock counts, stock by location and a reorder list. It refreshes from next week's export with a double-click.

![Dashboard sheet of output/stock_kpi_dashboard.xlsx](docs/dashboard.png)

> All data in this repo is made up for the demo. "Demo Corner Shop" is not a real business.

## Input: what the client sends

`input/stock_export.csv` (23 rows, extract):

```text
SKU;Product;Category;Location;Qty;Unit Cost;Reorder Point
sku-1002 ;Ballpoint pen blue (10 pack);Stationery;main store;6;3,49;8
SKU-1003;Desk lamp LED;Home;MAIN-STORE;3;18,90;4
SKU-1005;Scented candle;Home;Main Store; 15 ;€ 5,60;5
SKU-1006;Gift wrap roll;Gifts;Main Store;9;1,80;
SKU-1008;Standing desk;Furniture;Warehouse;3;1.095,00;2
SKU-1009;Photo frame 13x18;Gifts;Warehouse;-2;3,10;10
SKU-1009;Photo frame 13x18;Gifts;Pop up stand;n/a;3,10;4
TOTAL;;;;;;
```

What's wrong with it: 11 spellings of 3 locations, decimal commas, `€` signs, a thousands separator, a lowercase SKU with a trailing space, a negative count, `n/a` as a quantity, a missing reorder point, an exact duplicate row, a blank line and a total row from the till.

## Output: what the client gets

`output/stock_kpi_dashboard.xlsx`, with 4 sheets:

| Sheet | What it shows |
|---|---|
| **Dashboard** | 6 KPI tiles, stock by location, a chart and the reorder list |
| **Clean_Data** | 19 clean stock lines as an Excel table. Stock value and Status are formulas |
| **Data_Issues** | Every change made to the data, with its line number in the CSV. Nothing is fixed silently |
| **How_to_refresh** | The 3 refresh steps, inside the file |

The dashboard numbers are live Excel formulas (`SUMIFS`, `COUNTIFS`). If the client corrects a quantity in `Clean_Data`, the dashboard updates.

## Refresh next week (3 steps)

1. Export the stock list as CSV and save it as `input/stock_export.csv` (replace the old file).
2. Double-click `refresh.command` (Mac) or `refresh.bat` (Windows).
3. The new `output/stock_kpi_dashboard.xlsx` opens.

Full guide, including a new location or different column names: [REFRESH_GUIDE.md](REFRESH_GUIDE.md).

## KPI definitions

| KPI | Rule |
|---|---|
| Stock value | Qty × unit **cost** (not the selling price) |
| Low stock line | 0 < Qty ≤ reorder point |
| Out of stock line | Qty ≤ 0 (a negative count is set to 0 and logged) |
| No reorder point | Qty > 0 but no reorder point given: listed, not guessed |
| Products (SKUs) | Distinct SKUs across all locations |

Each "line" is one product at one location.

## Verified

The numbers below were worked out by hand from the sample rows. They are checked by `tests/test_kpis.py`.

| | Main Store | Warehouse | Pop-up Stand | **Total** |
|---|---:|---:|---:|---:|
| Units | 61 | 222 | 38 | **321** |
| Stock value | € 324.24 | € 4,171.15 | € 107.00 | **€ 4,602.39** |
| Low stock lines | 2 | 2 | 1 | **5** |
| Out of stock lines | 1 | 1 | 1 | **3** |

There are also 10 distinct SKUs and 1 line with no reorder point. 23 rows were read: 19 kept and 4 removed (blank, total, duplicate, unreadable quantity).

How it was checked:

- **9 unit tests** cover number parsing, cleaning, the hand-calculated KPIs, a second export in a different shape, and the workbook formulas.
- **A second spreadsheet app** recalculated a copy of the workbook that had no stored results (Apple Numbers 14.4). It showed the same totals.

## Reproduce

```bash
python3 -m pip install -r requirements.txt   # openpyxl, free
python3 stock_report.py                      # writes output/stock_kpi_dashboard.xlsx
python3 -m unittest discover tests           # 9 tests
```

Everything used is free: Python 3.9+ and openpyxl. You don't need an Excel licence to build the file. The output is a standard `.xlsx` file.

## Files

```text
input/stock_export.csv        messy sample export (fictional)
input/location_aliases.csv    spelling → location name, editable by the client
stock_report.py               cleaning, KPIs and workbook builder (one file)
refresh.command / .bat        double-click refresh for Mac / Windows
output/stock_kpi_dashboard.xlsx
tests/test_kpis.py
docs/dashboard.png            the screenshot above
```
