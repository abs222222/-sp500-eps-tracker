# S&P 500 EPS Tracker

Automated tool that downloads S&P 500 EPS data from S&P Global and maintains historical tracking in Google Sheets across multiple sector tabs.

## Features

- **Multi-Tab Tracking**: Tracks 3 sectors in separate Google Sheets tabs
  - S&P 500 Main Index (Row 8 data)
  - S&P 500 Consumer Discretionary (Row 9 data)  
  - S&P 500 Consumer Staples (Row 10 data)

- **Smart Date Logic**: Only adds new data when Excel date is newer than existing data
- **Proper Date Formatting**: Converts Excel dates to proper Google Sheets date format
- **Automated Scheduling**: Runs weekly on Wednesday at 12:00 AM
- **Historical Timeline**: Builds chronological data with each new date period

## File Structure

```
├── sp500_eps_tracker.py      # Main script
├── requirements.txt          # Python dependencies  
├── credentials.json          # Google Sheets API credentials (you provide)
├── run_scheduled.bat         # Windows batch file for scheduled execution
├── schedule_setup.bat        # Windows Task Scheduler setup script
├── SETUP.md                  # Detailed setup instructions
├── logs/                     # Automatic logging directory
└── .gitignore               # Excludes credentials and logs from git
```

## Quick Start

1. **Install Dependencies**: `pip install -r requirements.txt`
2. **Setup Google Sheets API**: Follow instructions in SETUP.md
3. **Create 3 tabs** in your Google Sheet: `S&P500`, `S&P500_CONS_DISC`, `S&P500_CONS_STPL`
4. **Set Environment Variables**:
   ```cmd
   set SPREADSHEET_ID=your_google_sheet_id
   set GOOGLE_SHEETS_CREDS=credentials.json
   ```
5. **Run**: `python sp500_eps_tracker.py`

## Data Layout

Each Google Sheets tab has the following structure:
- **A1**: Sector title (e.g., "S&P 500", "S&P 500 Consumer Discretionary")
- **A2+**: Dates (properly formatted as dates, not text)
- **B2+ to H2+**: EPS forecast data (7 values from Excel columns BT-BZ)

## Automation

**Weekly Schedule**: Every Wednesday at 12:00 AM

### Windows Setup:
1. Open Command Prompt as Administrator
2. Navigate: `cd C:\Users\adam_\SP50_ESTS`
3. Run: `schedule_setup.bat`

### Manual Commands:
```cmd
# View scheduled task
schtasks /query /tn "S&P500 EPS Tracker"

# Run manually for testing  
schtasks /run /tn "S&P500 EPS Tracker"

# Delete task
schtasks /delete /tn "S&P500 EPS Tracker" /f
```

## How It Works

1. **Downloads** Excel file from S&P Global
2. **Extracts** data from specific cells:
   - B2: Date field (goes to Google column A)
   - A8/A9/A10: Sector names (goes to Google A1 as titles)
   - BT8-BZ8/BT9-BZ9/BT10-BZ10: EPS data (goes to Google columns B-H)
3. **Compares** Excel B2 date with last date in Google Sheets
4. **If same date**: Skips update (no duplicates)
5. **If newer date**: Appends new row with properly formatted date
6. **Logs** all operations with monthly rotation

## Troubleshooting

- **Check logs**: `logs/sp500_eps_YYYYMM.log`
- **Verify tabs exist**: Must have exactly `S&P500`, `S&P500_CONS_DISC`, `S&P500_CONS_STPL`
- **Check permissions**: Google Sheet must be shared with service account email
- **Environment variables**: Ensure SPREADSHEET_ID is set correctly

## Data Sources

- **Excel URL**: https://www.spglobal.com/spdji/en/documents/additional-material/sp-500-eps-est.xlsx
- **Sheet**: "SECTOR EPS"
- **Rows**: 8 (S&P 500), 9 (Consumer Discretionary), 10 (Consumer Staples)
- **Columns**: B2 (date), A8-A10 (names), BT-BZ (EPS forecasts)