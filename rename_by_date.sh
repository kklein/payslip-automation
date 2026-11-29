#!/usr/bin/env bash
# Rename files on Google Drive like Lohnabrechnung_08-2024.pdf to
# 2024-08-Lohnabrechnung.pdf so that they sort chronologically. Files not
# matching <name>_MM-YYYY.pdf are left untouched, and a file is skipped if a
# file with the new name already exists.
#
# Uses token.json next to this script. With the drive.file scope, only files
# uploaded by this app are visible and can be renamed.
set -euo pipefail

cd "$(dirname "$0")"

pixi run python - <<'EOF'
import re

from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build

PATTERN = re.compile(r"^(.+)_(\d{2})-(\d{4})\.pdf$")

creds = Credentials.from_authorized_user_file("token.json")
service = build("drive", "v3", credentials=creds)

files = []
page_token = None
while True:
    result = (
        service.files()
        .list(
            q="trashed=false",
            fields="nextPageToken, files(id, name)",
            pageSize=1000,
            pageToken=page_token,
        )
        .execute()
    )
    files.extend(result.get("files", []))
    page_token = result.get("nextPageToken")
    if not page_token:
        break

existing_names = {file["name"] for file in files}

for file in sorted(files, key=lambda f: f["name"]):
    match = PATTERN.match(file["name"])
    if not match:
        continue
    name, month, year = match.groups()
    new_name = f"{year}-{month}-{name}.pdf"

    if new_name in existing_names:
        print(f"Skipping {file['name']}: {new_name} already exists.")
        continue

    service.files().update(fileId=file["id"], body={"name": new_name}).execute()
    existing_names.add(new_name)
    print(f"{file['name']} -> {new_name}")
EOF
