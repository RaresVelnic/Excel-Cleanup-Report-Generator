@echo off
setlocal

echo.
echo ==========================================
echo Excel Cleanup ^& Report Generator - Setup
echo ==========================================
echo.

REM Move to the folder where this script is located.
cd /d "%~dp0"

echo Project folder:
echo %cd%
echo.

REM Check if Python is available.
python --version >nul 2>&1
if errorlevel 1 (
    echo ERROR: Python was not found.
    echo Please install Python 3.11 or newer and try again.
    echo.
    pause
    exit /b 1
)

echo Python found:
python --version
echo.

REM Create virtual environment if it does not exist.
if not exist ".venv\Scripts\python.exe" (
    echo Creating virtual environment...
    python -m venv .venv
    if errorlevel 1 (
        echo ERROR: Could not create virtual environment.
        echo.
        pause
        exit /b 1
    )
) else (
    echo Virtual environment already exists.
)

echo.
echo Upgrading pip...
".venv\Scripts\python.exe" -m pip install --upgrade pip

echo.
echo Installing dependencies...
".venv\Scripts\python.exe" -m pip install -r requirements.txt

if errorlevel 1 (
    echo.
    echo ERROR: Dependency installation failed.
    echo.
    pause
    exit /b 1
)

echo.
echo Running tests...
set PYTHONPATH=src
".venv\Scripts\python.exe" -m pytest

if errorlevel 1 (
    echo.
    echo WARNING: Setup completed, but tests failed.
    echo Please check the test output above.
    echo.
    pause
    exit /b 1
)

echo.
echo ==========================================
echo Setup completed successfully.
echo You can now run start_gui.bat
echo ==========================================
echo.

pause
endlocal