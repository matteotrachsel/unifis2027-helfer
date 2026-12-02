#!/usr/bin/env python3
"""Laedt die Excel-Datei von Google Drive (via Service-Account) herunter.

Umgebungsvariablen:
    GDRIVE_FILE_ID       ID der Datei (aus dem Drive-Link .../d/<ID>/...)
    GDRIVE_SA_KEY        Inhalt der JSON-Schluesseldatei des Service-Accounts

Funktioniert fuer hochgeladene .xlsx-Dateien und fuer native Google Sheets
(diese werden als .xlsx exportiert). Gibt das Aenderungsdatum (TT.MM.JJJJ,
Zeitzone Europe/Zurich) auf stdout aus.
"""
import datetime as dt
import json
import os
import sys
from pathlib import Path
from zoneinfo import ZoneInfo

from google.oauth2 import service_account
from google.auth.transport.requests import AuthorizedSession

OUT = Path(__file__).resolve().parent / "Organisation UNIFIS2027.xlsx"
API = "https://www.googleapis.com/drive/v3/files/"
SHEET = "application/vnd.google-apps.spreadsheet"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def main():
    file_id = os.environ.get("GDRIVE_FILE_ID", "").strip()
    key = os.environ.get("GDRIVE_SA_KEY", "").strip()
    if not file_id or not key:
        sys.exit("GDRIVE_FILE_ID und GDRIVE_SA_KEY muessen gesetzt sein.")
    creds = service_account.Credentials.from_service_account_info(
        json.loads(key), scopes=["https://www.googleapis.com/auth/drive.readonly"])
    s = AuthorizedSession(creds)

    meta = s.get(API + file_id, params={"fields": "name,mimeType,modifiedTime", "supportsAllDrives": "true"})
    if meta.status_code == 404:
        sys.exit("Datei nicht gefunden – ist sie mit der E-Mail des Service-Accounts geteilt?")
    meta.raise_for_status()
    m = meta.json()

    if m["mimeType"] == SHEET:
        r = s.get(API + file_id + "/export", params={"mimeType": XLSX})
    else:
        r = s.get(API + file_id, params={"alt": "media", "supportsAllDrives": "true"})
    r.raise_for_status()
    OUT.write_bytes(r.content)

    modified = dt.datetime.fromisoformat(m["modifiedTime"].replace("Z", "+00:00"))
    print(modified.astimezone(ZoneInfo("Europe/Zurich")).strftime("%d.%m.%Y"))
    print(f"«{m['name']}» heruntergeladen ({len(r.content)} Bytes, geaendert {m['modifiedTime']})", file=sys.stderr)


if __name__ == "__main__":
    main()
