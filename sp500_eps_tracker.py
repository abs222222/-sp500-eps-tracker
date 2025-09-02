#!/usr/bin/env python3
"""
S&P 500 EPS Data Tracker - Multi-Tab Historical Tracking System

This script maintains automated historical EPS tracking across 3 sector tabs:
• S&P500: Main index (Excel row 8) 
• S&P500_CONS_DISC: Consumer Discretionary (Excel row 9)
• S&P500_CONS_STPL: Consumer Staples (Excel row 10)

Key Features:
• Smart date comparison - only adds data when Excel date is newer
• Proper date formatting in Google Sheets (not text)
• Automatic title updates in A1 of each tab
• Historical timeline building (A2, A3, A4... with dates)
• Weekly automation via Windows Task Scheduler

Data Flow:
1. Downloads Excel from S&P Global
2. Extracts B2 (date), A8-A10 (titles), BT-BZ columns (EPS data)
3. Compares Excel B2 date vs last date in each Google Sheet tab
4. Updates A1 with sector title, adds new row if date is newer
5. Logs all operations with error handling

Scheduled: Every Wednesday at 12:00 AM
"""

import os
import sys
import logging
import requests
import pandas as pd
from datetime import datetime
from typing import Optional, Tuple, List
import json
from pathlib import Path

# Google Sheets API imports
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

# Configure logging
LOG_DIR = Path(__file__).parent / 'logs'
LOG_DIR.mkdir(exist_ok=True)

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(LOG_DIR / f'sp500_eps_{datetime.now().strftime("%Y%m")}.log'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

# Configuration
EXCEL_URL = "https://www.spglobal.com/spdji/en/documents/additional-material/sp-500-eps-est.xlsx"
TEMP_FILE = "temp_sp500_eps.xlsx"
SHEET_NAME = "SECTOR EPS"

# Google Sheets configuration
# These should be set as environment variables or in a config file
GOOGLE_SHEETS_CREDENTIALS_FILE = os.getenv('GOOGLE_SHEETS_CREDS', 'credentials.json')
SPREADSHEET_ID = os.getenv('SPREADSHEET_ID', '')  # Your Google Sheet ID

# Multi-tab configuration
# Each tab pulls from a different row in the Excel file
TAB_CONFIGS = [
    {
        'sheet_name': 'S&P500',
        'excel_row': 8,  # Row 8 (0-indexed: 7)
        'description': 'S&P 500 Main Index'
    },
    {
        'sheet_name': 'S&P500_CONS_DISC',
        'excel_row': 9,  # Row 9 (0-indexed: 8)
        'description': 'S&P 500 Consumer Discretionary'
    },
    {
        'sheet_name': 'S&P500_CONS_STPL',
        'excel_row': 10,  # Row 10 (0-indexed: 9)
        'description': 'S&P 500 Consumer Staples'
    }
]

def get_cells_to_extract(excel_row: int) -> List[Tuple[int, int]]:
    """
    Get cell references for a specific Excel row
    
    Args:
        excel_row: The Excel row number (1-indexed)
        
    Returns:
        List of (row, column) tuples for extraction
    """
    row_idx = excel_row - 1  # Convert to 0-indexed
    return [
        (1, 1),     # B2 - Date field (always same)
        (row_idx, 0),    # A{row} - Sector name
        (row_idx, 71),   # BT{row} - Column BT
        (row_idx, 72),   # BU{row} - Column BU
        (row_idx, 73),   # BV{row} - Column BV
        (row_idx, 74),   # BW{row} - Column BW
        (row_idx, 75),   # BX{row} - Column BX
        (row_idx, 76),   # BY{row} - Column BY
        (row_idx, 77),   # BZ{row} - Column BZ
    ]

def get_cell_names(excel_row: int) -> List[str]:
    """
    Get cell names for logging purposes
    
    Args:
        excel_row: The Excel row number (1-indexed)
        
    Returns:
        List of cell names
    """
    return ['B2', f'A{excel_row}', f'BT{excel_row}', f'BU{excel_row}', 
            f'BV{excel_row}', f'BW{excel_row}', f'BX{excel_row}', 
            f'BY{excel_row}', f'BZ{excel_row}']


def download_excel_file(url: str, output_path: str) -> bool:
    """
    Downloads the Excel file from the specified URL
    
    Args:
        url: URL of the Excel file
        output_path: Path where the file should be saved
        
    Returns:
        True if successful, False otherwise
    """
    try:
        logger.info(f"Downloading Excel file from {url}")
        
        # Set headers to mimic a browser request
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
        }
        
        response = requests.get(url, headers=headers, timeout=30)
        response.raise_for_status()
        
        # Save the file
        with open(output_path, 'wb') as f:
            f.write(response.content)
        
        logger.info(f"Successfully downloaded file to {output_path}")
        return True
        
    except requests.RequestException as e:
        logger.error(f"Failed to download Excel file: {e}")
        return False
    except Exception as e:
        logger.error(f"Unexpected error during download: {e}")
        return False


def extract_eps_values(file_path: str, excel_row: int) -> Optional[List[str]]:
    """
    Extracts EPS values from multiple cells in the specified row of the SECTOR EPS sheet
    
    Args:
        file_path: Path to the Excel file
        excel_row: The row number to extract data from (1-indexed)
        
    Returns:
        List of cell values or None if extraction fails
    """
    try:
        logger.info(f"Opening Excel file: {file_path}")
        
        # Read the specific sheet
        df = pd.read_excel(file_path, sheet_name=SHEET_NAME, header=None)
        
        logger.info(f"Sheet dimensions: {df.shape}")
        
        # Get cell references for this specific row
        cells_to_extract = get_cells_to_extract(excel_row)
        cell_names = get_cell_names(excel_row)
        
        # Extract values from specified cells
        # Note: pandas uses 0-based indexing
        extracted_values = []
        
        for i, (row, col) in enumerate(cells_to_extract):
            try:
                cell_value = df.iloc[row, col] if col < df.shape[1] else ""
                # Convert to string and handle null values
                cell_value = str(cell_value) if pd.notna(cell_value) else ""
                extracted_values.append(cell_value)
                logger.info(f"Extracted {cell_names[i]}: {cell_value}")
            except IndexError:
                logger.warning(f"Cell {cell_names[i]} (row {row}, col {col}) is out of range")
                extracted_values.append("")
        
        if not any(extracted_values):
            logger.warning("All extracted values are empty")
            return None
            
        return extracted_values
        
    except IndexError as e:
        logger.error(f"Cell index out of range. Check if BT6/BT8 exist: {e}")
        logger.info("Sheet may have fewer columns than expected")
        return None
    except Exception as e:
        logger.error(f"Failed to extract EPS values: {e}")
        return None


def get_google_sheets_service():
    """
    Creates and returns a Google Sheets API service object
    
    Returns:
        Google Sheets service object or None if authentication fails
    """
    try:
        # Check if credentials file exists
        if not os.path.exists(GOOGLE_SHEETS_CREDENTIALS_FILE):
            logger.error(f"Credentials file not found: {GOOGLE_SHEETS_CREDENTIALS_FILE}")
            logger.info("Please set up Google Sheets API credentials (see documentation)")
            return None
        
        # Define the required scopes
        scopes = ['https://www.googleapis.com/auth/spreadsheets']
        
        # Authenticate using service account
        credentials = service_account.Credentials.from_service_account_file(
            GOOGLE_SHEETS_CREDENTIALS_FILE,
            scopes=scopes
        )
        
        # Build the service
        service = build('sheets', 'v4', credentials=credentials)
        logger.info("Successfully authenticated with Google Sheets API")
        
        return service
        
    except Exception as e:
        logger.error(f"Failed to authenticate with Google Sheets: {e}")
        return None


def get_existing_date_from_sheet(service, sheet_name: str) -> Optional[str]:
    """
    Gets the existing date from the LAST data row in the specified Google Sheet tab
    
    Args:
        service: Google Sheets API service object
        sheet_name: Name of the Google Sheets tab
        
    Returns:
        Date string from last data row or None if not found/error
    """
    try:
        if not SPREADSHEET_ID:
            logger.error("SPREADSHEET_ID environment variable not set")
            return None
        
        # Get all data in column A to find the last used row
        range_name = f"{sheet_name}!A:A"
        result = service.spreadsheets().values().get(
            spreadsheetId=SPREADSHEET_ID,
            range=range_name
        ).execute()
        
        values = result.get('values', [])
        
        # If no data or only header row, return None
        if not values or len(values) <= 1:
            logger.info(f"No existing data found in {sheet_name} (only header or empty)")
            return None
        
        # Get the last row with data (skip row 1 which is header)
        last_row_index = len(values) - 1
        if last_row_index >= 1 and len(values[last_row_index]) > 0:  # Make sure it's not header row
            existing_date = str(values[last_row_index][0])
            logger.info(f"Found existing date in {sheet_name} row {last_row_index + 1}: {existing_date}")
            return existing_date
        else:
            logger.info(f"No existing date found in last row of {sheet_name}")
            return None
            
    except Exception as e:
        logger.error(f"Failed to get existing date from sheet: {e}")
        return None


def find_next_available_row(service, sheet_name: str) -> int:
    """
    Finds the next available row in the specified Google Sheet tab (after header row)
    
    Args:
        service: Google Sheets API service object
        sheet_name: Name of the Google Sheets tab
        
    Returns:
        Next available row number (1-indexed), minimum 2 (after header)
    """
    try:
        if not SPREADSHEET_ID:
            logger.error("SPREADSHEET_ID environment variable not set")
            return 2  # Default to row 2 (after header)
        
        # Get all data in column A to find the last used row
        range_name = f"{sheet_name}!A:A"
        result = service.spreadsheets().values().get(
            spreadsheetId=SPREADSHEET_ID,
            range=range_name
        ).execute()
        
        values = result.get('values', [])
        next_row = len(values) + 1
        
        # Ensure we never go to row 1 (header row) - minimum is row 2
        if next_row < 2:
            next_row = 2
        
        logger.info(f"Next available row (after header): {next_row}")
        return next_row
        
    except Exception as e:
        logger.error(f"Failed to find next available row: {e}")
        return 2  # Default to row 2 (after header)


def format_date_for_google_sheets(date_str: str) -> str:
    """
    Convert Excel date format to a format Google Sheets recognizes as a date
    
    Args:
        date_str: Date string from Excel (e.g., "2025-08-28 00:00:00")
        
    Returns:
        Formatted date string that Google Sheets will recognize as a date
    """
    try:
        from datetime import datetime
        
        # Parse the Excel date
        if not date_str:
            return date_str
        
        date_str = str(date_str).strip()
        
        # Try to parse common Excel date formats
        formats_to_try = [
            '%Y-%m-%d %H:%M:%S',
            '%Y-%m-%d',
            '%m/%d/%Y',
            '%m/%d/%y',
            '%d/%m/%Y',
            '%d/%m/%y',
        ]
        
        parsed_date = None
        for fmt in formats_to_try:
            try:
                parsed_date = datetime.strptime(date_str, fmt)
                break
            except ValueError:
                continue
        
        if parsed_date:
            # Format as MM/DD/YYYY which Google Sheets recognizes as a date
            formatted = parsed_date.strftime('%m/%d/%Y')
            logger.info(f"Converted date '{date_str}' to '{formatted}'")
            return formatted
        else:
            logger.warning(f"Could not parse date '{date_str}', using original")
            return date_str
            
    except Exception as e:
        logger.error(f"Error formatting date '{date_str}': {e}")
        return date_str


def compare_dates(excel_date_str: str, sheet_date_str: str) -> str:
    """
    Compares two date strings and determines the action to take
    
    Args:
        excel_date_str: Date from Excel B2
        sheet_date_str: Date from Google Sheets A2
        
    Returns:
        'skip' if dates are same, 'update' if Excel date is newer, 'error' if comparison fails
    """
    try:
        from datetime import datetime
        
        # Try to parse dates - handle various formats
        def parse_date(date_str):
            if not date_str:
                return None
            
            # Clean the string
            date_str = str(date_str).strip()
            
            # Try common date formats
            formats = [
                '%Y-%m-%d',
                '%m/%d/%Y',
                '%m/%d/%y',
                '%d/%m/%Y',
                '%d/%m/%y',
                '%Y-%m-%d %H:%M:%S',
                '%m-%d-%Y',
                '%B %d, %Y',
                '%b %d, %Y',
            ]
            
            for fmt in formats:
                try:
                    return datetime.strptime(date_str, fmt).date()
                except ValueError:
                    continue
            
            logger.warning(f"Could not parse date: {date_str}")
            return None
        
        excel_date = parse_date(excel_date_str)
        sheet_date = parse_date(sheet_date_str) if sheet_date_str else None
        
        if excel_date is None:
            logger.error(f"Could not parse Excel date: {excel_date_str}")
            return 'error'
        
        if sheet_date is None:
            logger.info("No existing date in sheet, will update")
            return 'update'
        
        if excel_date == sheet_date:
            logger.info(f"Dates are the same ({excel_date}), skipping update")
            return 'skip'
        elif excel_date > sheet_date:
            logger.info(f"Excel date ({excel_date}) is newer than sheet date ({sheet_date}), will update")
            return 'update'
        else:
            logger.info(f"Excel date ({excel_date}) is older than sheet date ({sheet_date}), skipping")
            return 'skip'
            
    except Exception as e:
        logger.error(f"Error comparing dates: {e}")
        return 'error'


def update_google_sheet_smart(service, extracted_values: List[str], sheet_name: str) -> bool:
    """
    Smart update that compares dates and appends to next row if needed
    New layout: A1=title, A2+=dates, B2+=EPS data
    
    Args:
        service: Google Sheets API service object
        extracted_values: List of extracted values [B2_date, A{row}, BT{row}, BU{row}, ...]
        sheet_name: Name of the Google Sheets tab to update
        
    Returns:
        True if successful, False otherwise
    """
    try:
        if not SPREADSHEET_ID:
            logger.error("SPREADSHEET_ID environment variable not set")
            return False
        
        excel_date = extracted_values[0]    # B2 from Excel (date)
        sector_title = extracted_values[1]  # A8/A9/A10 from Excel (sector name)
        eps_data = extracted_values[2:]     # BT-BZ from Excel (EPS values)
        
        # First, update A1 with the sector title
        title_range = f"{sheet_name}!A1"
        title_body = {'values': [[sector_title]]}
        
        logger.info(f"Updating {sheet_name} A1 with title: {sector_title}")
        service.spreadsheets().values().update(
            spreadsheetId=SPREADSHEET_ID,
            range=title_range,
            valueInputOption='RAW',
            body=title_body
        ).execute()
        
        # Get existing date from last data row
        existing_date = get_existing_date_from_sheet(service, sheet_name)
        
        # Compare dates
        action = compare_dates(excel_date, existing_date)
        
        if action == 'skip':
            logger.info(f"No update needed for {sheet_name} - dates are the same")
            return True
        elif action == 'error':
            logger.error(f"Date comparison failed for {sheet_name}")
            return False
        
        # action == 'update' - need to add new data row
        next_row = find_next_available_row(service, sheet_name)
        
        # Convert Excel date to a format Google Sheets will recognize as a date
        formatted_date = format_date_for_google_sheets(excel_date)
        
        # Prepare data for the new row: [date, EPS1, EPS2, EPS3, EPS4, EPS5, EPS6, EPS7]
        # Date goes in column A, EPS data goes in columns B-H
        row_data = [formatted_date] + eps_data
        
        # Update the next available row (A to H columns)
        range_name = f"{sheet_name}!A{next_row}:H{next_row}"
        
        # Format the date properly
        body = {
            'values': [row_data]
        }
        
        logger.info(f"Adding new row {next_row} to {sheet_name} with date: {formatted_date}")
        result = service.spreadsheets().values().update(
            spreadsheetId=SPREADSHEET_ID,
            range=range_name,
            valueInputOption='USER_ENTERED',  # This will format dates properly
            body=body
        ).execute()
        
        updated_cells = result.get('updatedCells', 0)
        logger.info(f"Successfully added {updated_cells} cells to {sheet_name} row {next_row}")
        return True
        
    except Exception as e:
        logger.error(f"Failed to update Google Sheet: {type(e).__name__}: {str(e)}")
        import traceback
        logger.error(f"Traceback: {traceback.format_exc()}")
        return False



def process_single_tab(sheets_service, file_path: str, tab_config: dict) -> bool:
    """
    Process a single tab configuration
    
    Args:
        sheets_service: Google Sheets API service object
        file_path: Path to the Excel file
        tab_config: Configuration dictionary for the tab
        
    Returns:
        True if successful, False otherwise
    """
    sheet_name = tab_config['sheet_name']
    excel_row = tab_config['excel_row']
    description = tab_config['description']
    
    logger.info(f"Processing {description} (Sheet: {sheet_name}, Row: {excel_row})")
    
    try:
        # Extract EPS values for this specific row
        eps_values = extract_eps_values(file_path, excel_row)
        if eps_values is None:
            logger.error(f"Failed to extract EPS values for {sheet_name}")
            return False
        
        logger.info(f"Extracted values for {sheet_name}: {eps_values}")
        
        # Smart update Google Sheet for this tab
        if update_google_sheet_smart(sheets_service, eps_values, sheet_name):
            logger.info(f"Successfully updated {sheet_name}")
            return True
        else:
            logger.error(f"Failed to update {sheet_name}")
            return False
            
    except Exception as e:
        logger.error(f"Error processing {sheet_name}: {e}")
        return False


def main():
    """
    Main function that orchestrates the entire multi-tab process
    """
    logger.info("="*50)
    logger.info("Starting S&P 500 EPS data extraction for multiple tabs")
    
    success_count = 0
    error_count = 0
    
    try:
        # Step 1: Download the Excel file
        logger.info("Step 1: Downloading Excel file")
        if not download_excel_file(EXCEL_URL, TEMP_FILE):
            logger.error("Failed to download Excel file. Exiting.")
            sys.exit(1)
        
        # Step 2: Get Google Sheets service
        logger.info("Step 2: Authenticating with Google Sheets")
        sheets_service = get_google_sheets_service()
        if sheets_service is None:
            logger.error("Failed to authenticate with Google Sheets. Exiting.")
            sys.exit(1)
        
        # Step 3: Process each tab configuration
        logger.info("Step 3: Processing all tabs")
        for tab_config in TAB_CONFIGS:
            logger.info("-" * 30)
            if process_single_tab(sheets_service, TEMP_FILE, tab_config):
                success_count += 1
            else:
                error_count += 1
        
        # Step 4: Summary
        logger.info("-" * 30)
        logger.info(f"Processing complete: {success_count} successful, {error_count} failed")
        
        if error_count > 0:
            logger.warning(f"Some tabs failed to update ({error_count} errors)")
        else:
            logger.info("All tabs updated successfully!")
        
        # Clean up temporary file
        if os.path.exists(TEMP_FILE):
            os.remove(TEMP_FILE)
            logger.info("Cleaned up temporary file")
        
        logger.info("Process completed")
        
        # Exit with error code if any tab failed
        if error_count > 0:
            sys.exit(1)
        
    except KeyboardInterrupt:
        logger.info("Process interrupted by user")
        sys.exit(0)
    except Exception as e:
        logger.error(f"Unexpected error in main process: {e}")
        sys.exit(1)
    finally:
        # Ensure cleanup even on error
        if os.path.exists(TEMP_FILE):
            try:
                os.remove(TEMP_FILE)
            except:
                pass


if __name__ == "__main__":
    main()