@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"
echo.
echo ========================================
echo   Topic 01 - ROAS / rank analysis
echo ========================================
echo.
set "PY_CMD="
where py >nul 2>&1
if not errorlevel 1 set "PY_CMD=py"
if not defined PY_CMD (
    where python >nul 2>&1
    if not errorlevel 1 set "PY_CMD=python"
)
if not defined PY_CMD (
    echo ERROR: Python not found. Install from python.org
    pause
    exit /b 1
)
"%PY_CMD%" -m pip show streamlit >nul 2>&1
if errorlevel 1 (
    echo Installing packages...
    "%PY_CMD%" -m pip install streamlit pandas openpyxl plotly
    if errorlevel 1 (
        echo ERROR: pip install failed.
        pause
        exit /b 1
    )
)
echo Starting... Browser may open automatically.
echo Press Ctrl+C to stop.
echo.
if not exist "%~dp0topic01_roas_rank.py" (
    echo ERROR: topic01_roas_rank.py not found in this folder.
    pause
    exit /b 1
)
"%PY_CMD%" -m streamlit run "%~dp0topic01_roas_rank.py"
if errorlevel 1 (
    echo ERROR: Run failed.
    pause
    exit /b 1
)
pause
