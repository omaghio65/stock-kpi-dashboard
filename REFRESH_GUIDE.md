# Refresh guide (for the shop)

This takes about 2 minutes a week. You don't need to know any formulas.

## One-time setup (about 5 minutes)

1. Install Python (free) from python.org. On Windows, tick **"Add Python to PATH"** during setup.
2. Unzip this folder somewhere you'll find it again, for example `Documents/stock-report`.

The first refresh installs the one helper it needs (openpyxl) by itself.

## Every week

1. In your till or shop system, export the stock list as **CSV**.
2. Save it into the `input` folder as **`stock_export.csv`**. Replace the old file and keep the name.
3. Double-click **`refresh.command`** (Mac) or **`refresh.bat`** (Windows).
   - A black window shows the totals, then the new dashboard opens.
   - Mac, first time only: if macOS blocks the file, right-click it → **Open** → **Open**.
4. Look at the **Dashboard** sheet first, then **Data_Issues**. Data_Issues tells you which rows to re-count.

Old dashboards are overwritten. To keep history, rename the output file first, e.g. `stock_2026-12-13.xlsx`.

## When something changes

| Situation | What to do |
|---|---|
| A new shop location, or a new spelling of one | Add a line to `input/location_aliases.csv`: `spelling,Location name` |
| Your export uses other column names | Tell me the names, or add them to `HEADER_MAP` at the top of `stock_report.py` |
| A row shows "quantity unreadable" | Re-count that item, fix it in the till, export again |
| You correct a number by hand in `Clean_Data` | The dashboard updates straight away. The next refresh rebuilds everything from the CSV |

## Rules the report follows

- Stock value = quantity × unit **cost**.
- Low stock = more than 0 but at or below the reorder point.
- Out of stock = 0 or below. A negative count is set to 0 and listed in Data_Issues.
- No reorder point = the line is listed, not guessed.
- Exact duplicate rows, blank rows and the till's own TOTAL row are removed and listed.
