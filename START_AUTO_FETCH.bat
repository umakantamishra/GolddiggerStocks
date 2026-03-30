@echo off
title NSE Auto Fetcher — Starting...
color 0A
cls
cd /d "%~dp0"

echo ====================================================
echo   NSE AUTO FETCHER — Single Click Launcher
echo   Minimize this window after launch!
echo ====================================================
echo.

:: ── Step 1: Check Python ──────────────────────────────
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] Python not found!
    echo Install from: https://www.python.org/downloads/
    pause
    exit /b
)

:: ── Step 2: Install ALL dependencies silently ─────────
echo [1/4] Installing dependencies (silent)...
pip install undetected-chromedriver selenium requests openpyxl curl_cffi --quiet --disable-pip-version-check
echo [OK] Dependencies ready.

:: ── Step 3: Start NSE Auto Fetcher (minimized) ───────
echo [2/4] Starting NSE Auto Fetcher (background)...
start "NSE Auto Fetcher" /min cmd /c "color 0B && python "%~dp0nse_auto_fetch.py" --symbols NIFTY,BANKNIFTY,FINNIFTY,MIDCPNIFTY --interval 1 --headless true && pause"

:: ── Step 4: Wait for first fetch to complete ─────────
echo [3/4] Waiting 45 seconds for first data fetch...
timeout /t 45 /nobreak >nul

:: ── Step 5: Start NSE Server (serves data to HTML) ───
echo [4/4] Starting NSE Data Server...
if exist "%~dp0nse_server.py" (
    start "NSE Data Server" /min cmd /c "color 09 && python "%~dp0nse_server.py" --auto 1 --symbols NIFTY,BANKNIFTY,FINNIFTY,MIDCPNIFTY --force && pause"
    timeout /t 8 /nobreak >nul
)

:: ── Step 6: Open Dashboard ────────────────────────────
echo Opening NSE Dashboard...
if exist "%~dp0NSE_Options_Dashboard.html" (
    start "" "%~dp0NSE_Options_Dashboard.html"
)

cls
echo ====================================================
echo   ✅ NSE AUTO FETCHER IS RUNNING IN BACKGROUND
echo ====================================================
echo.
echo   2 windows are minimized in taskbar:
echo   [NSE Auto Fetcher] — fetches every 1 min
echo   [NSE Data Server]  — serves data to dashboard
echo.
echo   To STOP: Close both minimized windows
echo   Data saved to: NSE_raw_data\ folder
echo   Log file: NSE_raw_data\fetch_log.txt
echo.
echo   You can close THIS window now.
echo   The 2 background windows will keep running!
echo ====================================================
echo.
timeout /t 10 /nobreak >nul
exit
