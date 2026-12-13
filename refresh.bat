@echo off
REM Windows: double-click to rebuild output\stock_kpi_dashboard.xlsx from input\stock_export.csv
cd /d "%~dp0"
py -c "import openpyxl" 2>nul || py -m pip install --user -r requirements.txt
py stock_report.py && start "" "output\stock_kpi_dashboard.xlsx"
pause
