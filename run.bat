@echo off
cd /d "%~dp0"

where python >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python is not found in PATH.
    echo Please install Python 3.10+ from https://www.python.org/downloads/
    echo Make sure to check "Add Python to PATH".
    pause
    exit /b 1
)

python -c "import win32com.client, openpyxl" >nul 2>&1
if errorlevel 1 (
    echo Installing dependencies (pywin32, openpyxl)...
    python -m pip install -r requirements.txt
    if errorlevel 1 (
        echo [ERROR] Failed to install dependencies.
        pause
        exit /b 1
    )
)

echo Starting AutoCAD Sheet Set Builder...
python app.py
if errorlevel 1 (
    echo.
    echo [ERROR] Application exited with an error.
    pause
)
