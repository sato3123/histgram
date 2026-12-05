@echo off
rem ============================================================
rem  Build histogram_app.py into a single Windows exe
rem  Put this file in the same folder as histogram_app.py
rem  and double-click it.
rem ============================================================
cd /d "%~dp0"

where python >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Python not found. Install it from https://www.python.org/
    echo         and check "Add python.exe to PATH" during setup.
    pause
    exit /b 1
)

echo [1/3] Creating build environment (.venv) ...
if not exist .venv (
    python -m venv .venv || goto :fail
)
call .venv\Scripts\activate.bat

echo [2/3] Installing libraries ...
python -m pip install --upgrade pip >nul
python -m pip install matplotlib numpy openpyxl python-pptx pyinstaller || goto :fail

echo [3/3] Building exe ...
pyinstaller --noconfirm --clean --onefile --windowed ^
    --name HistogramTool ^
    --hidden-import openpyxl ^
    --hidden-import pptx ^
    --collect-data pptx ^
    histogram_app.py || goto :fail

echo.
echo ============================================================
echo  Done:  %~dp0dist\HistogramTool.exe
echo ============================================================
explorer "%~dp0dist"
pause
exit /b 0

:fail
echo.
echo [ERROR] Build failed. See the messages above.
pause
exit /b 1
