@echo off
chcp 65001 >nul
cd /d "%~dp0"

where python >nul 2>&1
if errorlevel 1 (
    echo [ПОМИЛКА] Python не знайдено в системі.
    echo Завантажте Python 3.10+ з https://www.python.org/downloads/
    echo При встановленні обов'язково поставте галочку "Add Python to PATH".
    pause
    exit /b 1
)

python -c "import win32com.client" >nul 2>&1
if errorlevel 1 (
    echo Встановлення залежностей (pywin32, openpyxl)...
    python -m pip install -r requirements.txt
    if errorlevel 1 (
        echo [ПОМИЛКА] Не вдалося встановити залежності.
        pause
        exit /b 1
    )
)

start "" pythonw app.py
if errorlevel 1 (
    python app.py
    pause
)
