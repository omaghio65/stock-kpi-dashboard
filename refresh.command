#!/bin/bash
# Mac: double-click to rebuild output/stock_kpi_dashboard.xlsx from input/stock_export.csv
cd "$(dirname "$0")" || exit 1
python3 -c "import openpyxl" 2>/dev/null || python3 -m pip install --user -r requirements.txt
python3 stock_report.py && open output/stock_kpi_dashboard.xlsx
read -n 1 -s -r -p "Done. Press any key to close."
