@echo off
:: run_updater-v20.bat
:: Native Windows 11 launcher for auto_excel_updater (English Version - Fully Interactive v20)
:: Handles virtual environment (.venv) creation, dependency installation, and delegates control to the interactive agent.

SETLOCAL EnableDelayedExpansion
title AI Benchmark Excel Agent - Windows 11 Launcher (v20 Fully Interactive)
color 0B

echo ===================================================================
echo  Native Windows 11 Agentic Excel Updater [English - Fully Interactive v20]
echo ===================================================================
echo.

:: 1. Force current working directory to the folder containing this batch script
cd /d "%~dp0"

:: 2. Verify Python installation
python --version >nul 2>&1
if errorlevel 1 (
    echo [!] Error: Python is not installed or not added to your system PATH.
    echo Please download and install Python [3.10 to 3.14] from python.org
    echo IMPORTANT: Make sure to check the box "Add Python to PATH" during installation.
    echo.
    pause
    exit /b 1
)

:: 3. Create virtual environment (.venv) if missing
if not exist .venv (
    echo [*] Creating isolated virtual environment [.venv]...
    python -m venv .venv
    if errorlevel 1 (
        echo [!] Error creating virtual environment.
        pause
        exit /b 1
    )
)

:: 4. Activate virtual environment
echo [*] Activating virtual environment...
call .venv\Scripts\activate.bat
if errorlevel 1 (
    echo [!] Error activating virtual environment .venv.
    pause
    exit /b 1
)

:: 5. Install required libraries
echo [*] Checking and installing dependencies [anthropic, openai, openpyxl, duckduckgo_search, beautifulsoup4, google-generativeai]...
python -m pip install --upgrade pip >nul 2>&1
python -m pip install anthropic openai openpyxl duckduckgo_search beautifulsoup4 google-generativeai --quiet
if errorlevel 1 (
    echo [!] Error installing dependencies.
    pause
    exit /b 1
)
echo [SUCCESS] Dependencies verified and installed!

:: 6. Locate latest version of auto_excel_updater script dynamically
set "PY_SCRIPT="
for /f "delims=" %%f in ('dir /b /o-n auto_excel_updater-*.py 2^>nul') do (
    if not defined PY_SCRIPT (
        set "PY_SCRIPT=%%f"
    )
)

if not defined PY_SCRIPT (
    echo [!] Error: Could not find any python script 'auto_excel_updater-*.py' in this directory.
    echo Please make sure auto_excel_updater-v20.py is saved in this folder.
    pause
    exit /b 1
)

echo [*] Launching interactive script: !PY_SCRIPT!
echo.

:: 7. Execute Python script
python !PY_SCRIPT!

if errorlevel 1 (
    echo.
    echo [!] Program terminated with an error. Please check the logs above for details.
    pause
    exit /b 1
)

echo.
echo ===================================================================
echo  Execution finished. Thank you for using the AI Benchmark Agent!
echo ===================================================================
pause
