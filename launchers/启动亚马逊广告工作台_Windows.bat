@echo off
title Amazon Ads Analyzer Workbench

echo ==================================================
echo   Amazon Ads Analyzer Workbench - Local Launcher
echo ==================================================
echo.

set "APP_DIR=%USERPROFILE%\amazon_ads_workbench"

where python >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Python 3.10+ not found. Please install from https://www.python.org/downloads/
    pause
    exit /b 1
)

where git >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Git not found. Please install from https://git-scm.com/downloads
    pause
    exit /b 1
)

if not exist "%APP_DIR%" (
    echo [1/3] Cloning workbench from GitHub to %APP_DIR% ...
    git clone https://github.com/aurorahuang0113-source/muse_skill.git "%APP_DIR%"
    if errorlevel 1 (
        echo [ERROR] Git clone failed. Please check your network connection.
        pause
        exit /b 1
    )
) else (
    echo [1/3] Updating workbench from GitHub ...
    cd /d "%APP_DIR%"
    git pull --ff-only
)

cd /d "%APP_DIR%"

if not exist ".venv" (
    echo [2/3] Creating virtual environment and installing dependencies ...
    python -m venv .venv
)

call ".venv\Scripts\activate.bat"
pip install -q -r requirements.txt

echo [3/3] Starting local workbench at http://127.0.0.1:8000 ...
start "" http://127.0.0.1:8000
python -m uvicorn workbench_app:app --host 127.0.0.1 --port 8000
pause
