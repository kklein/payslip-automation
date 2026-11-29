#!/usr/bin/env bash
# List the files this app has uploaded to Google Drive.
# With the drive.file scope, only files created by this app are visible.
set -euo pipefail

cd "$(dirname "$0")"

pixi run python -c "
import payslip
from google.oauth2.credentials import Credentials

creds = Credentials.from_authorized_user_file(payslip._TOKEN_PATH, payslip.SCOPES)
service = payslip._google_drive_service(creds)
files = (
    service.files()
    .list(q='trashed=false', fields='files(name,createdTime)', pageSize=1000)
    .execute()
    .get('files', [])
)
print(len(files), 'files')
for file in files:
    print(file['createdTime'], file['name'])
"
