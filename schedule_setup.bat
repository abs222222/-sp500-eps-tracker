@echo off
REM Windows Task Scheduler Setup for S&P 500 EPS Tracker
REM This script creates a scheduled task to run every Wednesday at 12:00 AM

echo Creating scheduled task for S&P 500 EPS Tracker...

REM Set environment variables for the task
set SCRIPT_DIR=%~dp0
set SCRIPT_PATH=%SCRIPT_DIR%sp500_eps_tracker.py
set LOG_PATH=%SCRIPT_DIR%logs\scheduled_task.log

REM Create the scheduled task
schtasks /create ^
    /tn "S&P500 EPS Tracker" ^
    /tr "python \"%SCRIPT_PATH%\" >> \"%LOG_PATH%\" 2>&1" ^
    /sc weekly ^
    /d WED ^
    /st 00:00 ^
    /ru "SYSTEM" ^
    /rl HIGHEST ^
    /f

if %ERRORLEVEL% EQU 0 (
    echo Task created successfully!
    echo.
    echo Task Details:
    echo - Name: S&P500 EPS Tracker
    echo - Schedule: Every Wednesday at 12:00 AM
    echo - Script: %SCRIPT_PATH%
    echo - Log: %LOG_PATH%
    echo.
    echo To view the task: schtasks /query /tn "S&P500 EPS Tracker"
    echo To run manually: schtasks /run /tn "S&P500 EPS Tracker"
    echo To delete task: schtasks /delete /tn "S&P500 EPS Tracker" /f
) else (
    echo Failed to create task. Make sure you're running as Administrator.
    pause
)

pause