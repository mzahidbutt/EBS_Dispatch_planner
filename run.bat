@echo off
REM ============================================================
REM  Dispatch Planner Agent - Windows Launcher
REM  Double-click this file to start the application.
REM ============================================================

title Dispatch Planner Agent

echo.
echo  ============================================================
echo   Dispatch Planner Agent - Starting...
echo  ============================================================
echo.

REM -- Check UV is available
where uv >nul 2>&1
if %ERRORLEVEL% neq 0 (
    echo  [ERROR] UV not found. Install it first:
    echo.
    echo    powershell -c "irm https://astral.sh/uv/install.ps1 | iex"
    echo.
    pause
    exit /b 1
)

REM -- Navigate to project folder
cd /d "%~dp0"

REM -- Run startup checks
echo  Running pre-flight checks...
uv run python startup_check.py
if %ERRORLEVEL% neq 0 (
    echo.
    echo  [ERROR] Startup checks failed. Fix the issues above, then retry.
    pause
    exit /b 1
)

echo.
echo  ============================================================
echo   All checks passed. Starting Flask server...
echo   Open your browser at: http://localhost:5000
echo   Press Ctrl+C to stop the server.
echo  ============================================================
echo.

uv run python app.py

pause
