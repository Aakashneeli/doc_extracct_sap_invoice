@echo off
echo Starting Invoice PDF to Excel Converter...
echo.

REM Check if virtual environment exists
if not exist "myvenv\Scripts\activate.bat" (
    echo Error: Virtual environment not found!
    echo Please run the setup first.
    pause
    exit /b 1
)

REM Activate virtual environment and run the GUI
call myvenv\Scripts\activate.bat
python invoice_gui.py

pause