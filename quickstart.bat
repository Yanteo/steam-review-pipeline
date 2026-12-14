@echo off
rem ================================================================
rem  Steam review pipeline - one click quickstart (Windows)
rem  Creates .venv, installs deps, checks env, runs sample pipeline.
rem ================================================================
setlocal
cd /d "%~dp0"

echo.
echo ============================================================
echo   Steam review pipeline - quickstart
echo ============================================================
echo.

where python >nul 2>&1
if errorlevel 1 (
    echo [ERROR] python not found in PATH.
    echo         Install Python 3.10 or newer from python.org
    echo         and tick "Add python.exe to PATH" during setup.
    echo.
    pause
    exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
    echo [1/4] creating virtual environment .venv ...
    python -m venv .venv
    if errorlevel 1 (
        echo [ERROR] venv creation failed.
        pause
        exit /b 1
    )
) else (
    echo [1/4] virtual environment already exists, reuse it
)
set "PY=.venv\Scripts\python.exe"

echo [2/4] installing dependencies ...
"%PY%" -m pip install --quiet --upgrade pip
"%PY%" -m pip install --quiet -r requirements.txt
if errorlevel 1 (
    echo       failed, retry with Tsinghua mirror ...
    "%PY%" -m pip install --quiet -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
)

echo [3/4] environment check ...
"%PY%" tools\check_env.py
echo.

echo [4/4] running the whole pipeline on sample data ...
"%PY%" tools\run_all.py --sample

echo.
echo ------------------------------------------------------------
echo Done. Open this file once in Excel or WPS so formulas recalc:
echo   data\三款游戏_评论分析_v8方法.xlsx
echo ------------------------------------------------------------
echo.
pause
