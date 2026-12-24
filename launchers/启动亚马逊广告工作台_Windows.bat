@echo off
chcp 65001 >nul
title 亚马逊广告分析器工作台 - 本地启动器

echo ==================================================
echo   亚马逊广告分析器工作台 (Amazon Ads Analyzer)
echo ==================================================
echo.

set "APP_DIR=%USERPROFILE%\amazon_ads_workbench"

where python >nul 2>nul
if %errorlevel% neq 0 (
    echo [错误] 未检测到 Python，请先安装 Python 3.10+：https://www.python.org/downloads/
    pause
    exit /b 1
)

where git >nul 2>nul
if %errorlevel% neq 0 (
    echo [错误] 未检测到 Git，请先安装 Git：https://git-scm.com/downloads
    pause
    exit /b 1
)

if not exist "%APP_DIR%" (
    echo [1/3] 首次运行，正在从 GitHub 下载工作台代码到 %APP_DIR% ...
    git clone https://github.com/aurorahuang0113-source/muse_skill.git "%APP_DIR%"
    if %errorlevel% neq 0 (
        echo [错误] 下载失败，请检查网络连接。
        pause
        exit /b 1
    )
) else (
    echo [1/3] 正在检查工作台更新...
    cd /d "%APP_DIR%"
    git pull --ff-only
)

cd /d "%APP_DIR%"

if not exist ".venv" (
    echo [2/3] 正在创建独立 Python 环境并安装依赖...
    python -m venv .venv
)

call ".venv\Scripts\activate.bat"
pip install -q -r requirements.txt

echo [3/3] 正在启动本地工作台并打开浏览器...
start "" http://127.0.0.1:8000
python -m uvicorn workbench_app:app --host 127.0.0.1 --port 8000
pause
