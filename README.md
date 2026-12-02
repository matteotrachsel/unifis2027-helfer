# UNIFIS 2027 Hasliberg – Helferinfo

Mobile Helfer-Webseite (DE/EN/FR) für das Skirennen UNIFIS 2027 Hasliberg (SAS).
Die Seite `docs/index.html` wird vollständig aus der Excel-Datei `Organisation UNIFIS2027.xlsx` erzeugt
und über GitHub Pages (Branch `main`, Ordner `/docs`) veröffentlicht.

## So aktualisiere ich die Seite

1. Neue Version von `Organisation UNIFIS2027.xlsx` in diesen Ordner legen (gleicher Dateiname).
   Die Excel-Datei wird **nicht** ins Repository übernommen (`.gitignore`).
2. Seite neu erzeugen:
   ```bash
   pip install openpyxl     # einmalig
   python build.py          # oder: python build.py --no-phones (ohne Telefonnummern)
   ```
   Warnungen zeigen Namen aus den Helferplänen, die nicht in der Helferliste stehen.
3. Lokal prüfen (optional): `python -m http.server -d docs` → http://localhost:8000
4. Veröffentlichen:
   ```bash
   git add docs/index.html
   git commit -m "Helferplan aktualisiert"
   git push
   ```
   GitHub Pages ist nach 1–2 Minuten aktuell.

## Automatisch aus Google Drive aktualisieren

Der Workflow `.github/workflows/update.yml` prüft alle 30 Minuten, ob sich die Excel-Datei auf
Google Drive geändert hat. Falls ja: `build.py` ausführen → `docs/index.html` committen → GitHub Pages
neu veröffentlichen. «Stand:» im Footer zeigt das Änderungsdatum der Excel-Datei.
Manuell auslösen: GitHub → Actions → «Seite aus Google Drive aktualisieren» → «Run workflow».

Einmalige Einrichtung (ca. 10 Minuten):

1. **Google Cloud Service-Account** anlegen: https://console.cloud.google.com → neues Projekt
   (z. B. «unifis-helfer») → «APIs & Dienste» → **Google Drive API** aktivieren →
   «Anmeldedaten» → «Anmeldedaten erstellen» → **Dienstkonto** → anlegen (keine Rollen nötig) →
   Dienstkonto öffnen → «Schlüssel» → «Schlüssel hinzufügen» → **JSON** → Datei wird heruntergeladen.
2. **Excel mit dem Service-Account teilen**: In Google Drive die Datei «Organisation UNIFIS2027.xlsx»
   → «Freigeben» → die E-Mail des Dienstkontos (`…@….iam.gserviceaccount.com`) als **Betrachter**
   hinzufügen. Die Datei muss *nicht* öffentlich geteilt werden.
3. **GitHub-Secrets** setzen: Repo → Settings → Secrets and variables → Actions → «New repository secret»
   - `GDRIVE_FILE_ID` = ID aus dem Drive-Link (`https://drive.google.com/file/d/<ID>/view`)
   - `GDRIVE_SA_KEY` = kompletter Inhalt der JSON-Schlüsseldatei
   - optional unter «Variables»: `NO_PHONES` = `true` → Seite ohne Telefonnummern
4. **Pages auf Actions umstellen**: Settings → Pages → Source: **GitHub Actions**.
5. Einmal manuell «Run workflow» starten und prüfen, dass er grün durchläuft.

Wichtig: Wird die Datei auf Drive gelöscht und neu hochgeladen, ändert sich die ID → Secret
`GDRIVE_FILE_ID` anpassen. Beim Ersetzen über «Verwalten → Neue Version hochladen» oder beim
direkten Bearbeiten bleibt die ID gleich.

## Hinweise
- Unterschiedliche Schreibweisen eines Namens (z. B. «Nick/Nicola/Nicky Niemeyer») werden in `build.py`
  unter `ALIASES` zusammengeführt; Zusätze in Klammern und Akzente werden beim Abgleich ignoriert.
- OK-Team und Rollen: `OK_TEAM` in `build.py`.
- Datenschutz: Die Seite enthält Namen (und ohne `--no-phones` Natel-Nummern). `noindex` ist gesetzt,
  die Seite ist aber für alle mit dem Link erreichbar.
