@echo off
title Production Line Scheduler
cd /d "%~dp0"

echo ========================================================
echo    Launching Production Line Scheduler...
echo ========================================================

:: 1. Check if Python is installed
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] Python is not installed or not in PATH.
    echo Please install Python 3.9+ from python.org and check "Add Python to PATH".
    pause
    exit /b
)

:: 2. Attempt to launch Streamlit natively
echo Starting local server...
python -m streamlit run app.py --server.headless=false

:: 3. If native launch fails, attempt dependency installation
if %errorlevel% neq 0 (
    echo.
    echo [WARNING] Launch failed. Missing dependencies detected.
    echo Installing required packages now...
    
    python -m pip install -r requirements.txt
    
    if %errorlevel% neq 0 (
        echo [ERROR] Failed to install dependencies. Please check your internet connection.
        pause
        exit /b
    )
    
    echo Dependencies installed successfully. Restarting app...
    python -m streamlit run app.py --server.headless=false
)

pause