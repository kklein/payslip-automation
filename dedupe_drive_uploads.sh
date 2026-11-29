#!/usr/bin/env bash
# Find files this app uploaded to Google Drive more than once and keep only the
# newest copy of each. Without --apply, only prints what would be trashed.
# Trashed files can be restored from the Google Drive trash for 30 days.
set -euo pipefail

cd "$(dirname "$0")"

pixi run python - "$@" <<'EOF'
import sys
from collections import defaultdict

import payslip
from google.oauth2.credentials import Credentials

apply = "--apply" in sys.argv[1:]

creds = Credentials.from_authorized_user_file(payslip._TOKEN_PATH, payslip.SCOPES)
service = payslip._google_drive_service(creds)

files_by_name = defaultdict(list)
for file in payslip.list_uploaded_files(service):
    files_by_name[file["name"]].append(file)

duplicates = []
for name, files in sorted(files_by_name.items()):
    newest, *older = sorted(files, key=lambda f: f["createdTime"], reverse=True)
    duplicates.extend(older)

for file in duplicates:
    print(file["createdTime"], file["name"])
print(f"{len(duplicates)} older duplicates across {len(files_by_name)} unique files.")

if not apply:
    print("Dry run. Re-run with --apply to move these to the Google Drive trash.")
    sys.exit()

for file in duplicates:
    service.files().update(fileId=file["id"], body={"trashed": True}).execute()
    print("Trashed", file["createdTime"], file["name"])
EOF
