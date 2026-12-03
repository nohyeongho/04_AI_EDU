@echo off
cd /d "%~dp0"
title SetModel Translation Preprocessing Tool

echo ========================================================
echo  Starting SetModel Translation Preprocessing Tool...
echo ========================================================
echo.

python --version > nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] Python is not installed or not in PATH.
    pause
    exit /b
)

echo [1/2] Checking required packages...
python -c "import fastapi, uvicorn, pandas, openpyxl" > nul 2>&1
if %errorlevel% neq 0 (
    echo [INFO] Installing required packages...
    python -m pip install fastapi uvicorn pandas openpyxl
)

echo [2/2] Starting local web server (http://127.0.0.1:8000)...
echo       Your web browser will open automatically.
echo       Keep this window open while using the tool.
echo.
python app.py

pause
