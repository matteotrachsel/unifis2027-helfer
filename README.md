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

## Hinweise
- Unterschiedliche Schreibweisen eines Namens (z. B. «Nick/Nicola/Nicky Niemeyer») werden in `build.py`
  unter `ALIASES` zusammengeführt; Zusätze in Klammern und Akzente werden beim Abgleich ignoriert.
- OK-Team und Rollen: `OK_TEAM` in `build.py`.
- Datenschutz: Die Seite enthält Namen (und ohne `--no-phones` Natel-Nummern). `noindex` ist gesetzt,
  die Seite ist aber für alle mit dem Link erreichbar.
