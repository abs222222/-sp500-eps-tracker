# S&P 500 EPS Tracker Setup Guide

## Overview
This script downloads S&P 500 EPS data from S&P Global and maintains historical tracking across 3 sector tabs in Google Sheets with smart date comparison logic.

## Prerequisites
- Python 3.7 or higher
- Google Cloud Platform account
- A Google Sheet to store the data

## Installation

### 1. Install Python Dependencies
```bash
pip install -r requirements.txt
```

### 2. Google Sheets API Setup

#### Step 1: Enable Google Sheets API
1. Go to [Google Cloud Console](https://console.cloud.google.com/)
2. Create a new project or select existing one
3. Enable the Google Sheets API:
   - Go to "APIs & Services" > "Library"
   - Search for "Google Sheets API"
   - Click on it and press "Enable"

#### Step 2: Create Service Account
1. Go to "APIs & Services" > "Credentials"
2. Click "Create Credentials" > "Service Account"
3. Fill in service account details:
   - Name: `sp500-eps-tracker`
   - Role: `Editor` (or create custom role with sheets permissions)
4. Click "Done"

#### Step 3: Create and Download Key
1. Click on the created service account
2. Go to "Keys" tab
3. Click "Add Key" > "Create new key"
4. Choose JSON format
5. Download the key file
6. Rename it to `credentials.json` and place in script directory

#### Step 4: Share Google Sheet with Service Account
1. Open your Google Sheet
2. Click "Share" button
3. Add the service account email (found in credentials.json as `client_email`)
4. Give "Editor" permissions
5. Click "Send"

### 3. Environment Configuration

Set the following environment variables:

**Windows (Command Prompt):**
```cmd
set GOOGLE_SHEETS_CREDS=credentials.json
set SPREADSHEET_ID=your_google_sheet_id_here
set SHEET_RANGE=Sheet1
```

**Windows (PowerShell):**
```powershell
$env:GOOGLE_SHEETS_CREDS = "credentials.json"
$env:SPREADSHEET_ID = "your_google_sheet_id_here"
$env:SHEET_RANGE = "Sheet1"
```

**Linux/Mac:**
```bash
export GOOGLE_SHEETS_CREDS="credentials.json"
export SPREADSHEET_ID="your_google_sheet_id_here"
export SHEET_RANGE="Sheet1"
```

**Note:** The SPREADSHEET_ID can be found in your Google Sheet URL:
`https://docs.google.com/spreadsheets/d/[SPREADSHEET_ID]/edit`

### 4. Create .env File (Optional)
Create a `.env` file in the script directory:
```
GOOGLE_SHEETS_CREDS=credentials.json
SPREADSHEET_ID=your_google_sheet_id_here
SHEET_RANGE=Sheet1
```

Then modify the script to use `python-dotenv`:
```bash
pip install python-dotenv
```

## Google Sheet Setup

Create a Google Sheet with **exactly 3 tabs** named:
- `S&P500` (for S&P 500 main index data)
- `S&P500_CONS_DISC` (for Consumer Discretionary data) 
- `S&P500_CONS_STPL` (for Consumer Staples data)

Each tab will automatically receive:
- **A1**: Sector title (auto-populated)
- **A2+**: Dates (properly formatted)
- **B2+ to H2+**: EPS forecast data (7 columns)

## Running the Script

### Manual Execution
```bash
python sp500_eps_tracker.py
```

### Data Extraction Details
The script extracts from the "SECTOR EPS" sheet:
- **B2**: Date field (same for all tabs)
- **Row 8**: S&P 500 main index data → `S&P500` tab
- **Row 9**: Consumer Discretionary data → `S&P500_CONS_DISC` tab  
- **Row 10**: Consumer Staples data → `S&P500_CONS_STPL` tab
- **Columns BT-BZ**: EPS forecast values (7 columns of data)

**Smart Logic**: Only adds new data when Excel B2 date is newer than the last date in each Google Sheets tab.

## Scheduling with Cron (Linux/Mac)

### Weekly Schedule (Every Monday at 9 AM)
1. Open crontab:
```bash
crontab -e
```

2. Add the following line:
```cron
0 9 * * 1 /usr/bin/python3 /path/to/sp500_eps_tracker.py >> /path/to/logs/cron.log 2>&1
```

### Cron Schedule Examples:
- Daily at 8 AM: `0 8 * * *`
- Every Sunday at 10 PM: `0 22 * * 0`
- First day of month at 6 AM: `0 6 1 * *`
- Every 6 hours: `0 */6 * * *`

### With Environment Variables in Cron:
```cron
0 9 * * 1 GOOGLE_SHEETS_CREDS=/path/to/credentials.json SPREADSHEET_ID=your_id SHEET_RANGE=Sheet1 /usr/bin/python3 /path/to/sp500_eps_tracker.py
```

## Scheduling with Task Scheduler (Windows)

### Automatic Setup (Recommended)
1. **Run as Administrator**: Right-click Command Prompt → "Run as administrator"
2. **Navigate to script directory**: `cd C:\Users\adam_\SP50_ESTS`
3. **Run setup script**: `schedule_setup.bat`

This creates a task that runs every **Wednesday at 12:00 AM**.

### Manual Setup
1. Open Task Scheduler
2. Click "Create Basic Task"
3. Name: "S&P500 EPS Tracker"
4. Trigger: Weekly, select Wednesday, 12:00 AM
5. Action: Start a program
6. Program: Full path to `run_scheduled.bat`
7. Start in: `C:\Users\adam_\SP50_ESTS`

### Task Management Commands
```batch
# View the scheduled task
schtasks /query /tn "S&P500 EPS Tracker"

# Run task manually for testing
schtasks /run /tn "S&P500 EPS Tracker"

# Delete the task
schtasks /delete /tn "S&P500 EPS Tracker" /f

# View task logs
type logs\scheduled_task.log
```

## Logging

Logs are saved in the `logs/` directory with monthly rotation:
- Format: `sp500_eps_YYYYMM.log`
- Location: Script directory/logs/

## Troubleshooting

### Common Issues:

1. **"Credentials file not found"**
   - Ensure `credentials.json` is in the script directory
   - Check the GOOGLE_SHEETS_CREDS environment variable

2. **"SPREADSHEET_ID environment variable not set"**
   - Set the SPREADSHEET_ID environment variable
   - Get the ID from your Google Sheet URL

3. **"Cell index out of range"**
   - The Excel structure may have changed
   - Download the file manually and check the actual cell positions
   - Update CELL_BT6 and CELL_BT8 in the script

4. **"Permission denied" Google Sheets error**
   - Ensure the service account email has edit access to your sheet
   - Check that the sheet is shared with the `client_email` from credentials.json

5. **SSL/Certificate errors**
   - Update certificates: `pip install --upgrade certifi`
   - Or add verify=False to requests (not recommended for production)

## Security Notes

1. **Keep credentials.json secure**
   - Never commit to version control
   - Add to .gitignore
   - Use appropriate file permissions

2. **Use environment variables for sensitive data**
   - Don't hardcode the SPREADSHEET_ID in the script
   - Consider using a secrets manager for production

3. **Limit service account permissions**
   - Only grant necessary Google Sheets permissions
   - Use a dedicated service account for this script

## Data Format

The script appends data in the following format:
| Timestamp | BT6 Value | BT8 Value |
|-----------|-----------|-----------|
| 2024-01-15 09:00:00 | 123.45 | 678.90 |

## Testing

Test the script components:
```bash
# Test download only
python -c "from sp500_eps_tracker import download_excel_file; download_excel_file('https://www.spglobal.com/spdji/en/documents/additional-material/sp-500-eps-est.xlsx', 'test.xlsx')"

# Test extraction
python -c "from sp500_eps_tracker import extract_eps_values; print(extract_eps_values('test.xlsx'))"
```

## Support

For issues:
1. Check the log files in the `logs/` directory
2. Verify all environment variables are set correctly
3. Ensure Google Sheets API is enabled and credentials are valid
4. Test each component separately using the testing commands above