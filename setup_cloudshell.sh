#!/usr/bin/env bash
# Einmalige Einrichtung: Google Drive -> GitHub Actions -> GitHub Pages
#
# In Google Cloud Shell ausfuehren (https://shell.cloud.google.com):
#   curl -fsSL https://raw.githubusercontent.com/matteotrachsel/unifis2027-helfer/main/setup_cloudshell.sh -o setup.sh
#   bash setup.sh
#
# Macht:
#   1. Google Drive API im Projekt «unifis-helfer» aktivieren
#   2. Service-Account «helfer-bot» anlegen + JSON-Schluessel erzeugen
#   3. GitHub-Secrets GDRIVE_FILE_ID und GDRIVE_SA_KEY setzen (via gh CLI)
#   4. Repo oeffentlich machen, GitHub Pages auf «GitHub Actions» stellen
#   5. Schluesseldatei loeschen, Workflow einmal starten
# Danach fehlt nur noch: Excel in Google Drive mit der ausgegebenen E-Mail teilen.
set -euo pipefail

REPO="matteotrachsel/unifis2027-helfer"
FILE_ID="1MkyLyEizunK1HZsAGIMjndNqWz0V4w11"   # Organisation UNIFIS2027.xlsx
SA_NAME="helfer-bot"
PROJECT="${1:-$(gcloud projects list --filter='name:unifis-helfer' --format='value(projectId)' | head -n1)}"

[ -n "$PROJECT" ] || { echo "Projekt «unifis-helfer» nicht gefunden. Aufruf: bash setup.sh <PROJEKT-ID>"; exit 1; }
SA_EMAIL="$SA_NAME@$PROJECT.iam.gserviceaccount.com"
KEY="$(mktemp --suffix=.json)"
trap 'rm -f "$KEY"' EXIT

echo "==> Projekt: $PROJECT"
gcloud config set project "$PROJECT" >/dev/null

echo "==> 1. Google Drive API aktivieren"
gcloud services enable drive.googleapis.com

echo "==> 2. Service-Account $SA_EMAIL"
if ! gcloud iam service-accounts describe "$SA_EMAIL" >/dev/null 2>&1; then
  gcloud iam service-accounts create "$SA_NAME" --display-name="UNIFIS Helferseite (Drive lesen)"
  sleep 5
fi
gcloud iam service-accounts keys create "$KEY" --iam-account="$SA_EMAIL"

echo "==> 3. GitHub"
command -v gh >/dev/null || { echo "gh CLI fehlt (in Cloud Shell normalerweise vorhanden)."; exit 1; }
gh auth status >/dev/null 2>&1 || gh auth login --hostname github.com --git-protocol https --web
gh secret set GDRIVE_SA_KEY  -R "$REPO" < "$KEY"
gh secret set GDRIVE_FILE_ID -R "$REPO" --body "$FILE_ID"
echo "    Secrets gesetzt."

echo "==> 4. Repo oeffentlich + Pages via GitHub Actions"
gh repo edit "$REPO" --visibility public --accept-visibility-change-consequences || true
if gh api "repos/$REPO/pages" >/dev/null 2>&1; then
  gh api -X PUT "repos/$REPO/pages" -f build_type=workflow >/dev/null
else
  gh api -X POST "repos/$REPO/pages" -f build_type=workflow >/dev/null
fi
echo "    Pages: https://matteotrachsel.github.io/unifis2027-helfer/"

echo
echo "=================================================================="
echo " LETZTER SCHRITT – Excel in Google Drive teilen:"
echo "   «Organisation UNIFIS2027.xlsx» -> Freigeben -> als Betrachter:"
echo "   $SA_EMAIL"
echo "   (Haekchen «Personen benachrichtigen» entfernen)"
echo "=================================================================="
read -r -p "Enter druecken, sobald geteilt – dann starte ich den Workflow ... " _
gh workflow run update.yml -R "$REPO" && echo "Workflow gestartet: https://github.com/$REPO/actions"
