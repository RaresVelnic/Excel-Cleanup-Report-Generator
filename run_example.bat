@echo off
setlocal

echo.
echo ==========================================
echo Running example report generation
echo ==========================================
echo.

cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo ERROR: Virtual environment not found.
    echo Please run setup_windows.bat first.
    echo.
    pause
    exit /b 1
)

if not exist "examples\output" (
    mkdir examples\output
)

set PYTHONPATH=src

".venv\Scripts\python.exe" -m excel_cleanup_report --input examples\messy_invoices.csv --output examples\output\cleaned_report.xlsx

echo.
echo Done. Check:
echo examples\output\cleaned_report.xlsx
echo.

pause
endlocal