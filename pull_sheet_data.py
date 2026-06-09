#!/usr/bin/env python3
"""
Google Sheets Data Pull Script

Connects to a Google Sheet and extracts data using the Google Sheets API.

Setup:
1. uv venv .venv && uv pip install gspread google-auth google-auth-oauthlib
2. Place your OAuth credentials in sheets_credential.json
3. First run will open a browser for authorization
4. Tokens are saved to token.json for reuse

Usage:
    uv run python pull_sheet_data.py <SPREADSHEET_ID> [SHEET_NAME] [OUTPUT_FILE]

Example:
    uv run python pull_sheet_data.py 1BxiMVs0XRA5nFMdKvBdBZjgmUUqptlbs74OgVE2upms
    uv run python pull_sheet_data.py 1BxiMVs0XRA5nFMdKvBdBZjgmUUqptlbs74OgVE2upms "Sheet1"
"""

import os
import sys
import json
from datetime import datetime

import gspread
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow


SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets.readonly",
    "https://www.googleapis.com/auth/drive.readonly",
]

CREDENTIALS_FILE = os.path.join(
    os.path.dirname(os.path.abspath(__file__)), "sheets_credential.json"
)
TOKEN_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "token.json")


def authenticate():
    """Authenticate with Google Sheets API using OAuth 2.0."""
    if not os.path.exists(CREDENTIALS_FILE):
        print(f"Error: Credentials file not found at {CREDENTIALS_FILE}")
        sys.exit(1)

    creds = None

    if os.path.exists(TOKEN_FILE):
        with open(TOKEN_FILE, "r") as f:
            token_data = json.load(f)
            creds = Credentials.from_authorized_user_info(token_data, SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(google.auth.transport.requests.Request())
        else:
            with open(CREDENTIALS_FILE, "r") as f:
                client_config = json.load(f)

            flow = InstalledAppFlow.from_client_config(
                client_config, SCOPES
            )
            creds = flow.run_local_server(port=0)

        with open(TOKEN_FILE, "w") as f:
            f.write(creds.to_json())

    return gspread.authorize(creds)


def pull_sheet_data(spreadsheet_id, sheet_name=None):
    """Pull all data from a Google Sheet."""
    client = authenticate()

    try:
        spreadsheet = client.open_by_key(spreadsheet_id)
    except gspread.SpreadsheetNotFound:
        print(f"Error: Spreadsheet '{spreadsheet_id}' not found.")
        print("Make sure you have access to this sheet.")
        sys.exit(1)

    if sheet_name:
        try:
            worksheet = spreadsheet.worksheet(sheet_name)
        except gspread.WorksheetNotFound:
            print(f"Error: Sheet '{sheet_name}' not found.")
            print(f"Available sheets: {[s.title for s in spreadsheet.worksheets()]}")
            sys.exit(1)
    else:
        worksheet = spreadsheet.sheet1

    print(f"Reading from: {worksheet.title}")
    print(f"Rows: {worksheet.row_count}, Columns: {worksheet.col_count}")
    print("-" * 50)

    data = worksheet.get_all_values()

    if not data:
        print("No data found in the sheet.")
        return []

    headers = data[0]
    rows = data[1:]

    print(f"\nHeaders: {headers}")
    print(f"Total rows: {len(rows)}")
    print("-" * 50)

    for i, row in enumerate(rows[:10], 1):
        print(f"Row {i}: {row}")

    if len(rows) > 10:
        print(f"... and {len(rows) - 10} more rows")

    return data


def save_to_json(data, output_file=None):
    """Save sheet data to JSON file."""
    if not data or len(data) < 2:
        print("No data to save.")
        return

    headers = data[0]
    rows = data[1:]

    json_data = []
    for row in rows:
        record = {}
        for i, header in enumerate(headers):
            record[header] = row[i] if i < len(row) else ""
        json_data.append(record)

    if output_file is None:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_file = f"sheet_data_{timestamp}.json"

    with open(output_file, "w", encoding="utf-8") as f:
        json.dump(json_data, f, indent=2, ensure_ascii=False)

    print(f"\nData saved to: {output_file}")
    print(f"Records: {len(json_data)}")
    return output_file


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)

    spreadsheet_id = sys.argv[1]
    sheet_name = sys.argv[2] if len(sys.argv) > 2 else None
    output_file = sys.argv[3] if len(sys.argv) > 3 else None

    data = pull_sheet_data(spreadsheet_id, sheet_name)

    if data and len(data) > 1:
        save_to_json(data, output_file)


if __name__ == "__main__":
    main()
