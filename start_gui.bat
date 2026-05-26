@echo off
setlocal

echo.
echo ==========================================
echo Starting Excel Cleanup ^& Report Generator
echo ==========================================
echo.

REM Move to the folder where this script is located.
cd /d "%~dp0"

REM Check if virtual environment exists.
if not exist ".venv\Scripts\python.exe" (
    echo ERROR: Virtual environment not found.
    echo Please run setup_windows.bat first.
    echo.
    pause
    exit /b 1
)

set PYTHONPATH=src

".venv\Scripts\python.exe" -m excel_cleanup_report --gui

if errorlevel 1 (
    echo.
    echo ERROR: The application closed with an error.
    echo.
    pause
    exit /b 1
)

endlocal