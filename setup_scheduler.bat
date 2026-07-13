@echo off
echo ============================================
echo  ScaleX Signal Fetcher - Windows Scheduler
echo ============================================
echo.
echo This will schedule fetch_signals.py to run
echo every Monday at 8:00 AM automatically.
echo.

:: Get current directory
set SCRIPT_DIR=%~dp0
set PYTHON_PATH=python
set SCRIPT_PATH=%SCRIPT_DIR%fetch_signals.py

echo Script location: %SCRIPT_PATH%
echo.

:: Create the scheduled task
schtasks /create /tn "ScaleX Weekly Signal Refresh" /tr "%PYTHON_PATH% %SCRIPT_PATH%" /sc weekly /d MON /st 08:00 /f

if %errorlevel% == 0 (
    echo.
    echo SUCCESS! Scheduled task created.
    echo ScaleX will automatically fetch fresh signals
    echo every Monday at 8:00 AM.
    echo.
    echo To run manually anytime:
    echo   python fetch_signals.py
    echo.
    echo To check scheduled tasks:
    echo   taskschd.msc
) else (
    echo.
    echo Failed to create scheduled task.
    echo Please run this file as Administrator.
    echo Right-click setup_scheduler.bat and select
    echo "Run as administrator"
)

echo.
pause
