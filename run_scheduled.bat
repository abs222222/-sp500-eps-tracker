@echo off
REM Batch file for scheduled task execution
REM This ensures environment variables are set correctly

cd /d "%~dp0"

REM Set environment variables
set GOOGLE_SHEETS_CREDS=credentials.json
set SPREADSHEET_ID=1BSuHH6yLJ8nMiHA3mFSFOmdX8iPtKpZ_HQVA3CPKuOI
set SHEET_RANGE=S&P500

REM Run the Python script
python sp500_eps_tracker.py

REM Log the exit code
echo Script finished with exit code: %ERRORLEVEL%