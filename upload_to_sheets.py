#!/usr/bin/env python3
"""
Upload Job_Search_Tracker_Master.xlsx to Google Drive and convert it
automatically into a native Google Sheets spreadsheet.

Supports either:
  1. OAuth 2.0 Desktop client secrets (`credentials.json`, caches `token.json`)
  2. Google Service Account JSON (`--service-account sa.json` or GOOGLE_APPLICATION_CREDENTIALS)

Usage:
    python upload_to_sheets.py
    python upload_to_sheets.py --file Job_Search_Tracker_Master.xlsx --name "My Job Search Tracker"
    python upload_to_sheets.py --folder-id <DRIVE_FOLDER_ID>
"""

from __future__ import annotations

import argparse
import os
from pathlib import Path

from google.auth.transport.requests import Request
from google.oauth2 import service_account
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload

SCOPES = ["https://www.googleapis.com/auth/drive.file"]
GOOGLE_SHEETS_MIME = "application/vnd.google-apps.spreadsheet"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def get_drive_credentials(
    credentials_path: Path,
    token_path: Path,
    service_account_path: Path | None,
):
    """Obtain Google Drive API credentials via Service Account or OAuth Desktop flow."""
    sa_env = os.environ.get("GOOGLE_APPLICATION_CREDENTIALS")
    effective_sa = service_account_path or (Path(sa_env) if sa_env else None)

    if effective_sa:
        if not effective_sa.exists():
            raise FileNotFoundError(f"Service account file not found: {effective_sa}")
        return service_account.Credentials.from_service_account_file(
            str(effective_sa), scopes=SCOPES
        )

    creds = None
    if token_path.exists():
        creds = Credentials.from_authorized_user_file(str(token_path), SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            if not credentials_path.exists():
                raise FileNotFoundError(
                    f"OAuth credentials not found at '{credentials_path}'.\n"
                    "Download OAuth Desktop Client JSON from Google Cloud Console "
                    "as 'credentials.json', or pass --service-account <path>."
                )
            flow = InstalledAppFlow.from_client_secrets_file(str(credentials_path), SCOPES)
            creds = flow.run_local_server(port=0)
        token_path.write_text(creds.to_json(), encoding="utf-8")

    return creds


def upload_and_convert(
    xlsx_path: Path,
    sheet_name: str,
    folder_id: str | None,
    creds,
) -> dict:
    """Upload the .xlsx file to Google Drive as a converted Google Spreadsheet."""
    if not xlsx_path.exists():
        raise FileNotFoundError(f"Workbook not found: {xlsx_path}")

    service = build("drive", "v3", credentials=creds)

    file_metadata: dict = {
        "name": sheet_name,
        "mimeType": GOOGLE_SHEETS_MIME,
    }
    if folder_id:
        file_metadata["parents"] = [folder_id]

    media = MediaFileUpload(str(xlsx_path), mimetype=XLSX_MIME, resumable=True)
    created = (
        service.files()
        .create(
            body=file_metadata,
            media_body=media,
            fields="id, name, webViewLink, mimeType",
        )
        .execute()
    )
    return created


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Upload and convert Job_Search_Tracker_Master.xlsx to Google Sheets."
    )
    parser.add_argument(
        "--file",
        type=Path,
        default=Path("Job_Search_Tracker_Master.xlsx"),
        help="Path to the local .xlsx workbook (default: Job_Search_Tracker_Master.xlsx)",
    )
    parser.add_argument(
        "--name",
        type=str,
        default=None,
        help="Target spreadsheet name in Google Drive (defaults to file stem)",
    )
    parser.add_argument(
        "--folder-id",
        type=str,
        default=None,
        help="Optional Google Drive folder ID to place the converted spreadsheet into",
    )
    parser.add_argument(
        "--credentials",
        type=Path,
        default=Path("credentials.json"),
        help="Path to OAuth Desktop client secrets JSON (default: credentials.json)",
    )
    parser.add_argument(
        "--token",
        type=Path,
        default=Path("token.json"),
        help="Path to cached OAuth token JSON (default: token.json)",
    )
    parser.add_argument(
        "--service-account",
        type=Path,
        default=None,
        help="Optional path to a Service Account JSON key file",
    )
    args = parser.parse_args()

    target_name = args.name or args.file.stem
    creds = get_drive_credentials(
        credentials_path=args.credentials,
        token_path=args.token,
        service_account_path=args.service_account,
    )
    result = upload_and_convert(
        xlsx_path=args.file,
        sheet_name=target_name,
        folder_id=args.folder_id,
        creds=creds,
    )

    print("Uploaded and converted to Google Sheets successfully!")
    print(f"  Name: {result.get('name')}")
    print(f"  ID:   {result.get('id')}")
    print(f"  URL:  {result.get('webViewLink')}")


if __name__ == "__main__":
    main()
