#!/usr/bin/env python3
"""Erzeugt docs/index.html (Helferinfo UNIFIS 2027 Hasliberg) aus der Excel-Datei.

Aufruf:
    python build.py                 # mit Telefonnummern
    python build.py --no-phones     # ohne Telefonnummern
    python build.py --xlsx andere.xlsx
"""
import argparse
import datetime as dt
import json
import re
import sys
import unicodedata
from pathlib import Path

try:
    import openpyxl
except ImportError:  # pragma: no cover
    sys.exit("Bitte zuerst installieren: pip install openpyxl")

ROOT = Path(__file__).resolve().parent
DEFAULT_XLSX = ROOT / "Organisation UNIFIS2027.xlsx"
OUT = ROOT / "docs" / "index.html"

# Unterschiedliche Schreibweisen derselben Person (normalisierter Schluessel -> normalisierter Schluessel)
ALIASES = {
    "nicola niemeyer": "nicky niemeyer",
    "nick niemeyer": "nicky niemeyer",
}
# Eintraege der Helferliste, die keine Personen sind
EXCLUDE = {"start zeitmessung hasliberg", "ziel zeitmessung hasliberg", "fotograph"}

# Abendessen (Angaben stehen nicht im Excel): Zeiten und Ort hier anpassen
DINNER = {"place": "Hotel Panorama", "dinFr": "20:30", "dinSa": "19:00"}

OK_TEAM = [
    ("Alpin / Gesamtleitung", ["Michael Toneatti", "Matteo Trachsel"]),
    ("Helfer", ["Simone Grünig"]),
    ("Kommunikation / WhatsApp", ["Angela Aeschlimann"]),
    ("Material", ["Lukas Dellenbach", "Michael Toneatti"]),
    ("Finanzen", ["Lorenz Zuber"]),
    ("Sponsoring", ["Dominik Zurbuchen", "Manuela Zürcher"]),
    ("Events / Hotels", ["Laura Schmid"]),
]

INVISIBLE = re.compile("[\u200b-\u200f\u202a-\u202e\ufeff]")


def clean(v):
    """Trimmt Strings, entfernt unsichtbare Steuerzeichen."""
    if v is None:
        return ""
    if isinstance(v, str):
        v = INVISIBLE.sub("", v).replace("\xa0", " ")
        return re.sub(r"\s+", " ", v).strip()
    return v


def sclean(v):
    return "" if v is None else clean(str(v))


def fmt_time(v):
    if v is None or v == "":
        return ""
    if isinstance(v, dt.datetime):
        return v.strftime("%H:%M")
    if isinstance(v, dt.time):
        return v.strftime("%H:%M")
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        frac = float(v) % 1
        mins = int(round(frac * 24 * 60)) % (24 * 60)
        return f"{mins // 60:02d}:{mins % 60:02d}"
    return clean(str(v))


def display_name(name):
    """Entfernt Zusaetze in Klammern, z. B. «(Samstag)»."""
    return re.sub(r"\s*\([^)]*\)", "", clean(name)).strip()


def key(name):
    n = display_name(name)
    n = unicodedata.normalize("NFKD", n)
    n = "".join(c for c in n if not unicodedata.combining(c)).lower()
    n = re.sub(r"\s+", " ", n).strip()
    return ALIASES.get(n, n)


def is_x(v):
    return isinstance(v, str) and clean(v).lower().startswith("x")


# Spalten der Helferliste werden ueber die Ueberschrift (Zeile 1) gefunden, nicht ueber die Position.
# So bleibt der Build korrekt, wenn im Excel Spalten eingefuegt oder verschoben werden.
HL_COLUMNS = {
    "name": ["name"],
    "sektion": ["sas sektion", "sektion"],
    "sa": ["helfer samstag", "helfer sa"],
    "so": ["helfer sonntag", "helfer so"],
    "accFr": ["unterkunft freitag", "unterkunft fr"],
    "accSa": ["unterkunft samstag", "unterkunft sa"],
    "dinFr": ["abendessen freitag", "abendessen fr"],
    "dinSa": ["abendessen samstag", "abendessen sa"],
    "phone": ["natel", "telefon", "handy", "mobile"],
}


def find_columns(header, spec, sheet):
    heads = [re.sub(r"\s+", " ", str(clean(h) or "")).lower() for h in header]
    cols = {}
    for field, names in spec.items():
        idx = next((i for n in names for i, h in enumerate(heads) if h == n), None)          # exakt
        if idx is None:
            idx = next((i for n in names for i, h in enumerate(heads) if h.startswith(n)), None)  # Anfang
        if idx is None:
            sys.exit(f"FEHLER [{sheet}]: Spalte «{names[0]}» nicht gefunden. Ueberschriften: {[h for h in heads if h]}")
        cols[field] = idx
    return cols


def has_dinner(v):
    """Angemeldet = «x» oder anderer Eintrag (z. B. «bezahlt selbst»); leer, «nein», «-» = nicht angemeldet."""
    v = sclean(v).lower()
    return bool(v) and v not in ("-", "–", "0") and not v.startswith(("nein", "kein"))


def plausible_phone(phone):
    return len(re.sub(r"\D", "", phone or "")) >= 9


def read_helferliste(wb, warnings):
    ws = wb["Helferliste"]
    rows = ws.iter_rows(values_only=True)
    c = find_columns(next(rows), HL_COLUMNS, "Helferliste")
    people = {}
    for row in rows:
        row = list(row) + [None] * 30
        name = clean(row[c["name"]])
        if not name:
            continue
        if name.lower() == "total":
            break
        k = key(name)
        if k in EXCLUDE:
            continue
        phone = sclean(row[c["phone"]])
        if phone and not plausible_phone(phone):
            warnings.append(f"WARNUNG [Helferliste]: «{name}»: Natel «{phone}» sieht nicht wie eine Nummer aus – weggelassen")
            phone = ""
        acc = {}
        for f in ("accFr", "accSa"):
            v = sclean(row[c[f]])
            if v and not re.search(r"zimmer\s*\d+", v, re.I) and v.lower() != "kein zimmer":
                warnings.append(f"WARNUNG [Helferliste]: «{name}»: Unterkunft «{v}» ist keine Zimmerangabe – nicht angezeigt")
                v = ""
            acc[f] = v
        people[k] = {
            "name": display_name(name),
            "sektion": sclean(row[c["sektion"]]),
            "sa": is_x(row[c["sa"]]),
            "so": is_x(row[c["so"]]),
            "accFr": acc["accFr"],
            "accSa": acc["accSa"],
            "dinFr": has_dinner(row[c["dinFr"]]),
            "dinSa": has_dinner(row[c["dinSa"]]),
            "phone": phone,
        }
    return people


def plan_columns(header, sheet):
    """Findet die Spalten eines Helferplans ueber die Ueberschriften. Treffpunkt und Zeit folgen je direkt
    auf die Aufgabe. Fehlt eine Pflichtspalte, bricht der Build ab, statt falsche Daten zu publizieren."""
    heads = [str(clean(h) or "").lower() for h in header] + [""] * 3

    def find(label, test, required=True):
        i = next((i for i, h in enumerate(heads) if test(h)), None)
        if i is None and required:
            sys.exit(f"FEHLER [{sheet}]: Spalte «{label}» nicht gefunden. Ueberschriften: {[h for h in heads if h]}")
        return i

    c = {
        "name": find("Name", lambda h: h == "name"),
        "funk": find("Funkgeräte", lambda h: h.startswith("funk") and "jury" not in h),
        "jury": find("Funkgeräte Jury", lambda h: h.startswith("funk") and "jury" in h, required=False),
        "sektion": find("Sektion", lambda h: h.startswith("sektion"), required=False),
    }
    c["phases"] = [find("Freitag/Samstag (Vorabend)", lambda h: h in ("freitag", "samstag", "vorabend"))]
    c["phases"] += [find(f"Aufgabe {n}", lambda h, n=n: h.startswith(f"aufgabe {n}")) for n in range(1, 5)]
    for i in c["phases"]:
        if heads[i + 1] != "treffpunkt" or heads[i + 2] != "zeit":
            sys.exit(f"FEHLER [{sheet}]: Nach «{heads[i]}» muessen «Treffpunkt» und «Zeit» folgen, "
                     f"gefunden: «{heads[i + 1]}», «{heads[i + 2]}».")
    return c


def read_plan(wb, sheet):
    ws = wb[sheet]
    rows_iter = ws.iter_rows(values_only=True)
    header = next(rows_iter)
    c = plan_columns(header, sheet)
    eve = clean(header[c["phases"][0]])
    rows = []
    for row in rows_iter:
        name = clean(row[c["name"]])
        if not name:
            continue
        if name.lower() == "legende":
            break
        rows.append({
            "key": key(name),
            "rawName": name,
            "funk": is_x(row[c["funk"]]),
            "jury": c["jury"] is not None and is_x(row[c["jury"]]),
            "sektion": sclean(row[c["sektion"]]) if c["sektion"] is not None else "",
            "phases": [{"task": sclean(row[i]), "place": sclean(row[i + 1]), "time": fmt_time(row[i + 2])}
                       for i in c["phases"]],
        })
    return eve, rows


PROGRAM = {"insp1": "Besichtigung 1. Lauf", "start1": "Start 1. Lauf",
           "insp2": "Besichtigung 2. Lauf", "start2": "Start 2. Lauf"}


def read_program(wb, sheet, warnings):
    """Rennzeiten aus dem Block unter der Legende des Helferplans («Besichtigung 1 Lauf», «Start 1 Lauf» …).
    Die Zeit ist die erste Uhrzeit rechts vom Text. Fehlt eine Angabe, gibt es nur eine Warnung."""
    prog, legend = {}, False
    for row in wb[sheet].iter_rows(values_only=True):
        legend = legend or any(sclean(v).lower() == "legende" for v in row[:4])
        if not legend:
            continue
        for i, v in enumerate(row):
            m = re.match(r"(besichtigung|start)\s*([12])\.?\s*lauf", sclean(v), re.I)
            if m:
                time = next((x for x in map(fmt_time, row[i + 1:i + 5]) if re.fullmatch(r"\d{1,2}:\d{2}", x)), "")
                if time:
                    prog.setdefault(("insp" if m[1].lower() == "besichtigung" else "start") + m[2], time)
    for k, label in PROGRAM.items():
        if k not in prog:
            warnings.append(f"WARNUNG [{sheet}]: «{label}» mit Uhrzeit nicht gefunden – wird nicht angezeigt")
    return prog


def tel(phone):
    p = re.sub(r"[^\d+]", "", phone or "")
    return p


def build(xlsx, no_phones, stand=None):
    wb = openpyxl.load_workbook(xlsx, data_only=True)
    warnings = []
    helfer = read_helferliste(wb, warnings)
    days = {}
    for d, sheet in (("sa", "Helferplan Samstag"), ("so", "Helferplan Sonntag")):
        eve, rows = read_plan(wb, sheet)
        for r in rows:
            if r["key"] not in helfer and r["key"] not in EXCLUDE:
                warnings.append(f"WARNUNG [{sheet}]: «{r['rawName']}» nicht in der Helferliste gefunden")
        days[d] = {"eve": eve, "rows": rows, "prog": read_program(wb, sheet, warnings)}

    # Personenverzeichnis
    people = {}
    for k, h in helfer.items():
        people[k] = dict(h)
    for d in ("sa", "so"):
        for r in days[d]["rows"]:
            p = people.setdefault(r["key"], {"name": display_name(r["rawName"]), "sektion": "", "sa": False,
                                             "so": False, "accFr": "", "accSa": "", "phone": ""})
            p[d] = True
            if not p["sektion"] and r["sektion"]:
                p["sektion"] = r["sektion"]
    for p in people.values():
        p["tel"] = tel(p["phone"])
        if no_phones:
            p["phone"] = p["tel"] = ""

    ok = []
    for role, names in OK_TEAM:
        members = []
        for n in names:
            p = people.get(key(n))
            members.append({"name": n, "phone": p["phone"] if p else "", "tel": p["tel"] if p else ""})
        ok.append({"role": role, "members": members})

    for d in days.values():
        for r in d["rows"]:
            r.pop("rawName", None)

    data = {"people": people, "days": days, "ok": ok,
            "dinner": DINNER, "built": stand or dt.date.today().strftime("%d.%m.%Y"), "phones": not no_phones}
    js = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
    js = js.replace("<", "\\u003c").replace(">", "\\u003e").replace("&", "\\u0026")
    html = TEMPLATE.replace("/*__DATA__*/null", js)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text(html, encoding="utf-8")
    for w in warnings:
        print(w, file=sys.stderr)
    n_sa, n_so = len(days["sa"]["rows"]), len(days["so"]["rows"])
    print(f"OK: {OUT.relative_to(ROOT)} geschrieben – {len(people)} Personen, Samstag {n_sa}, Sonntag {n_so}"
          + (" (ohne Telefonnummern)" if no_phones else ""))


TEMPLATE = r"""<!doctype html>
<html lang="de">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<meta name="robots" content="noindex,nofollow">
<meta name="theme-color" content="#002B5C">
<title>UNIFIS 2027 · Helferinfo</title>
<link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64'%3E%3Crect width='64' height='64' rx='12' fill='%23002B5C'/%3E%3Ctext x='32' y='41' font-family='Arial' font-weight='700' font-size='22' fill='white' text-anchor='middle'%3ESAS%3C/text%3E%3C/svg%3E">
<style>
:root{--navy:#002B5C;--blue:#1F5FAD;--light:#8EB4E3;--bg:#EEF4FB;--text:#14213D;--muted:#5B6B82;--line:#D9E3F0;--card:#fff;--r:14px}
*{box-sizing:border-box}
html{-webkit-text-size-adjust:100%}
body{margin:0;background:var(--bg);color:var(--text);font:16px/1.45 -apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Helvetica,Arial,sans-serif;padding-bottom:env(safe-area-inset-bottom)}
a{color:var(--blue)}
header{background:var(--navy);color:#fff;padding:calc(12px + env(safe-area-inset-top)) calc(16px + env(safe-area-inset-right)) 12px calc(16px + env(safe-area-inset-left))}
.hwrap{max-width:760px;margin:0 auto;display:flex;align-items:center;gap:12px}
.logo{background:#fff;color:var(--navy);font-weight:800;letter-spacing:.5px;border-radius:8px;padding:6px 8px;font-size:15px;line-height:1;flex:none}
.htxt{flex:1;min-width:0}
.htxt b{display:block;font-size:17px;line-height:1.2}
.htxt span{display:block;font-size:12px;opacity:.82;line-height:1.3}
.lang{display:flex;gap:2px;flex:none}
.lang button{background:transparent;border:1px solid rgba(255,255,255,.35);color:#fff;font:600 12px/1 inherit;min-width:34px;min-height:34px;border-radius:8px;cursor:pointer}
.lang button[aria-pressed=true]{background:#fff;color:var(--navy)}
nav{position:sticky;top:0;z-index:10;background:#fff;border-bottom:1px solid var(--line);box-shadow:0 2px 8px rgba(0,43,92,.06)}
nav .nwrap{max-width:760px;margin:0 auto;display:flex;overflow-x:auto;scrollbar-width:none;padding:0 calc(8px + env(safe-area-inset-right)) 0 calc(8px + env(safe-area-inset-left))}
nav .nwrap::-webkit-scrollbar{display:none}
nav button{flex:1 0 auto;min-height:48px;padding:0 9px;border:0;background:none;color:var(--muted);font:600 13.5px/1 inherit;border-bottom:3px solid transparent;cursor:pointer;white-space:nowrap}
nav button[aria-selected=true]{color:var(--navy);border-bottom-color:var(--navy)}
main{max-width:760px;margin:0 auto;padding:16px calc(16px + env(safe-area-inset-right)) 8px calc(16px + env(safe-area-inset-left))}
section[hidden]{display:none}
h2{font-size:20px;margin:4px 0 12px;color:var(--navy)}
h3{font-size:16px;margin:20px 0 8px;color:var(--navy)}
.card{background:var(--card);border-radius:var(--r);border:1px solid var(--line);padding:14px 16px;margin-bottom:12px;box-shadow:0 1px 2px rgba(0,43,92,.04)}
label.lbl{display:block;font-weight:600;font-size:14px;margin-bottom:6px;color:var(--muted)}
select,input[type=search]{width:100%;min-height:48px;font:16px inherit;color:var(--text);border:1px solid var(--line);border-radius:12px;padding:0 12px;background:#fff}
select:focus,input:focus,button:focus-visible{outline:3px solid var(--light);outline-offset:1px}
.seg{display:flex;background:#fff;border:1px solid var(--line);border-radius:12px;padding:4px;gap:4px;margin:12px 0}
.seg button{flex:1;min-height:44px;border:0;border-radius:9px;background:none;font:600 15px inherit;color:var(--muted);cursor:pointer}
.seg button[aria-pressed=true]{background:var(--blue);color:#fff}
.pills{display:flex;gap:6px;overflow-x:auto;padding-bottom:4px;margin:0 -2px 12px;scrollbar-width:none}
.pills::-webkit-scrollbar{display:none}
.pills button{flex:none;min-height:44px;padding:0 14px;border:1px solid var(--line);background:#fff;border-radius:22px;font:600 14px inherit;color:var(--text);cursor:pointer}
.pills button[aria-pressed=true]{background:var(--navy);border-color:var(--navy);color:#fff}
.who{font-size:20px;font-weight:700;color:var(--navy);margin:0}
.sub{color:var(--muted);font-size:14px}
.chips{display:flex;flex-wrap:wrap;gap:6px;margin-top:8px}
.chip{display:inline-flex;align-items:center;gap:4px;background:var(--bg);border:1px solid var(--line);border-radius:16px;padding:4px 10px;font-size:14px;color:var(--text)}
.chip.info{background:#E3EDF9;border-color:#C7D9F0;color:var(--navy);font-weight:600}
button.chip{cursor:pointer;min-height:36px;font:14px inherit}
.chip.me{background:var(--blue);border-color:var(--blue);color:#fff;font-weight:700}
.tl{position:relative;margin:8px 0 0;padding:0;list-style:none}
.tl:before{content:"";position:absolute;left:11px;top:8px;bottom:8px;width:3px;background:var(--light);border-radius:2px}
.tl li{position:relative;padding:0 0 16px 36px}
.tl li:last-child{padding-bottom:0}
.tl li:before{content:"";position:absolute;left:4px;top:6px;width:11px;height:11px;border-radius:50%;background:#fff;border:3px solid var(--blue)}
.tl li.empty:before{border-color:var(--line)}
.tl .ph{font-size:12px;text-transform:uppercase;letter-spacing:.5px;color:var(--muted);font-weight:700;display:flex;align-items:center;gap:8px;flex-wrap:wrap}
.tl .task{font-weight:600;margin-top:2px}
.tl li.empty .task{color:var(--muted);font-weight:400}
.badge{display:inline-block;background:var(--blue);color:#fff;border-radius:8px;padding:2px 8px;font-size:13px;font-weight:700;letter-spacing:.2px;text-transform:none;white-space:nowrap}
.badge.txt{background:#E3EDF9;color:var(--navy)}
.place{font-size:14px;color:var(--muted);margin-top:2px}
.note{background:#FFF8E5;border:1px solid #F1DFA6;color:#5C4500;border-radius:var(--r);padding:12px 14px}
.empty-state{color:var(--muted);text-align:center;padding:24px 8px}
.grp .gh{display:flex;gap:10px;align-items:flex-start}
.grp .gt{flex:1;font-weight:600}
.grp.mine{border-color:var(--blue);box-shadow:0 0 0 2px rgba(31,95,173,.18)}
.count{color:var(--muted);font-size:13px}
.btn{display:flex;align-items:center;justify-content:center;gap:8px;min-height:48px;padding:0 16px;border-radius:12px;background:var(--blue);color:#fff;text-decoration:none;font-weight:600;border:0;margin:8px 0}
.btn.sec{background:#fff;color:var(--blue);border:1px solid var(--line)}
.btn.sm{display:inline-flex;min-height:44px;margin:0;padding:0 12px;font-size:14px;flex:none}
.maplinks a{display:flex;align-items:center;justify-content:space-between;min-height:48px;border-bottom:1px solid var(--line);text-decoration:none;color:var(--text);font-weight:600}
.maplinks a:last-child{border-bottom:0}
.maplinks a span{color:var(--blue);font-weight:400;font-size:14px}
svg.sketch{width:100%;height:auto;display:block}
.disc{font-size:13px;color:var(--muted);margin-top:8px}
.row{display:flex;align-items:center;gap:10px;padding:8px 0;border-bottom:1px solid var(--line);min-height:56px}
.row:last-child{border-bottom:0}
.row .rn{flex:1;min-width:0}
.row .rn b{display:block;overflow-wrap:anywhere}
.tag{display:inline-block;font-size:11px;font-weight:700;border-radius:6px;padding:1px 6px;margin-right:4px;background:var(--bg);color:var(--navy);border:1px solid var(--line)}
.role{font-size:13px;color:var(--muted);font-weight:700;text-transform:uppercase;letter-spacing:.4px;margin-top:10px}
.role:first-child{margin-top:0}
.rooms{margin-top:12px;padding-top:10px;border-top:1px solid var(--line)}
.rtitle{font-weight:700;color:var(--navy);font-size:15px}
.room{margin-top:6px}
.duo{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:6px 16px}
.duo>div{min-width:0;overflow-wrap:anywhere}
.room .role{margin-top:0}
.duo .sub b{color:var(--text);font-weight:600}
.yes{color:var(--blue)}
.prog{display:grid;grid-template-columns:1fr auto auto;gap:6px 8px;align-items:center;margin-top:4px}
.prog .role{margin-top:0;white-space:nowrap}
.rname{font-weight:600}
footer{max-width:760px;margin:8px auto 24px;padding:0 16px;color:var(--muted);font-size:13px;text-align:center}
</style>
</head>
<body>
<header><div class="hwrap">
  <div class="logo" aria-hidden="true">SAS</div>
  <div class="htxt"><b>UNIFIS 2027 · Hasliberg</b><span data-i="subtitle"></span></div>
  <div class="lang" role="group" aria-label="Sprache / Language / Langue">
    <button data-lang="de">DE</button><button data-lang="en">EN</button><button data-lang="fr">FR</button>
  </div>
</div></header>
<nav><div class="nwrap" role="tablist">
  <button role="tab" data-tab="me" data-i="tabMe"></button>
  <button role="tab" data-tab="sa" data-i="tabSa"></button>
  <button role="tab" data-tab="so" data-i="tabSo"></button>
  <button role="tab" data-tab="map" data-i="tabMap"></button>
  <button role="tab" data-tab="contacts" data-i="tabContacts"></button>
</div></nav>
<main>
  <section id="tab-me">
    <div class="card">
      <label class="lbl" for="who" data-i="whoAreYou"></label>
      <select id="who"></select>
    </div>
    <div class="seg" role="group" id="meDay">
      <button data-day="sa" data-i="saturday"></button><button data-day="so" data-i="sunday"></button>
    </div>
    <div id="meOut"></div>
  </section>
  <section id="tab-sa" hidden></section>
  <section id="tab-so" hidden></section>
  <section id="tab-map" hidden></section>
  <section id="tab-contacts" hidden>
    <h2 data-i="okTeam"></h2>
    <div class="card" id="okList"></div>
    <h2 data-i="allHelpers"></h2>
    <input type="search" id="search" autocomplete="off">
    <div class="card" id="helperList" style="margin-top:12px"></div>
  </section>
</main>
<footer id="foot"></footer>
<script>
"use strict";
var DATA = /*__DATA__*/null;
var I18N = {
 de:{subtitle:"Helferinfo – Schweizerischer Akademischer Skiclub",tabMe:"Mein Einsatz",tabSa:"Samstag",tabSo:"Sonntag",tabMap:"Pistenplan",tabContacts:"Kontakte",
  whoAreYou:"Wer bist du?",choose:"– Name auswählen –",saturday:"Samstag",sunday:"Sonntag",radio:"📻 Funkgerät SAS (Kanal 1)",radioJury:"📻 Funkgerät Jury",bed:"🛏 Unterkunft",rooms:"🛏 Zimmer",prog:"🏁 Rennprogramm",runCol:" ",run1:"1. Lauf",run2:"2. Lauf",inspection:"Besichtigung",start:"Start",nightBoth:"Nächte Fr → So",nightFr:"Nacht Fr → Sa",nightSa:"Nacht Sa → So",roomWith:"mit",roomAlone:"allein im Zimmer",noRoom:"kein Zimmer",dinner:"🍽 Abendessen",dinYes:"✓ angemeldet",dinNo:"nicht angemeldet",
  eve:"Vorabend",p1:"Vor dem Rennen",p2:"1. Lauf",p3:"2. Lauf",p4:"Nach dem Rennen",noTask:"keine Aufgabe",
  team:"Mit dir im Team",alone:"Niemand sonst mit derselben Aufgabe.",notAssigned:"Du bist an diesem Tag nicht eingeteilt. Bitte beim OK melden (Helfer: Simone Grünig).",
  pickFirst:"Wähle oben deinen Namen, um deinen persönlichen Einsatzplan zu sehen.",overview:"Gesamtübersicht",persons:"Personen",person:"Person",nobody:"In dieser Phase sind keine Aufgaben eingetragen.",
  officialMaps:"Offizielle Pläne",mapsHint:"Der offizielle Pistenplan ist urheberrechtlich geschützt und deshalb nur verlinkt.",
  siteMH:"Meiringen-Hasliberg (Bergbahnen)",siteWM:"Pistenplan & heute offen",sketch:"Schematische Skizze",
  sketchDisc:"Nicht massstabsgetreu – genaue Lage siehe Helferbriefing.",gmaps:"In Google Maps öffnen",fisLinks:"Rennen / FIS",fisEvent:"FIS Event-Details",fisProg:"Ausschreibung & Programm (PDF)",
  okTeam:"OK-Team",allHelpers:"Alle Helfer",search:"Suchen (Name, Sektion)…",call:"📞 Anrufen",noResults:"Keine Treffer.",
  footer:"Stand: {d} · Änderungen vorbehalten – massgebend ist das Briefing vor Ort.",open:"öffnen",
  gondola:"Gondelbahn",meet:"Treffpunkt",restaurant:"Bergrestaurant",piste:"Rennpiste",start:"Start",finish:"Zielgelände",Freitag:"Freitag",Samstag:"Samstag"},
 en:{subtitle:"Volunteer info – Swiss Academic Ski Club",tabMe:"My shifts",tabSa:"Saturday",tabSo:"Sunday",tabMap:"Piste map",tabContacts:"Contacts",
  whoAreYou:"Who are you?",choose:"– Select your name –",saturday:"Saturday",sunday:"Sunday",radio:"📻 SAS radio (channel 1)",radioJury:"📻 Jury radio",bed:"🛏 Accommodation",rooms:"🛏 Room",prog:"🏁 Race schedule",runCol:" ",run1:"Run 1",run2:"Run 2",inspection:"Inspection",start:"Start",nightBoth:"Nights Fri → Sun",nightFr:"Night Fri → Sat",nightSa:"Night Sat → Sun",roomWith:"with",roomAlone:"alone in the room",noRoom:"no room",dinner:"🍽 Dinner",dinYes:"✓ registered",dinNo:"not registered",
  eve:"Evening before",p1:"Before the race",p2:"1st run",p3:"2nd run",p4:"After the race",noTask:"no task",
  team:"Your team",alone:"Nobody else has the same task.",notAssigned:"You are not scheduled on this day. Please contact the OC (volunteers: Simone Grünig).",
  pickFirst:"Select your name above to see your personal schedule.",overview:"Overview",persons:"people",person:"person",nobody:"No tasks in this phase.",
  officialMaps:"Official maps",mapsHint:"The official piste map is copyrighted and therefore only linked.",
  siteMH:"Meiringen-Hasliberg (lifts)",siteWM:"Piste map & open today",sketch:"Schematic sketch",
  sketchDisc:"Not to scale – see the volunteer briefing for exact locations.",gmaps:"Open in Google Maps",fisLinks:"Race / FIS",fisEvent:"FIS event details",fisProg:"Invitation & programme (PDF, German)",
  okTeam:"Organising committee",allHelpers:"All volunteers",search:"Search (name, section)…",call:"📞 Call",noResults:"No results.",
  footer:"Updated: {d} · Subject to change – the on-site briefing is authoritative.",open:"open",
  gondola:"Gondola",meet:"Meeting point",restaurant:"Mountain restaurant",piste:"Race piste",start:"Start",finish:"Finish area",Freitag:"Friday",Samstag:"Saturday"},
 fr:{subtitle:"Infos bénévoles – Ski-Club Académique Suisse",tabMe:"Mon engagement",tabSa:"Samedi",tabSo:"Dimanche",tabMap:"Plan des pistes",tabContacts:"Contacts",
  whoAreYou:"Qui es-tu ?",choose:"– Choisir ton nom –",saturday:"Samedi",sunday:"Dimanche",radio:"📻 Radio SAS (canal 1)",radioJury:"📻 Radio jury",bed:"🛏 Logement",rooms:"🛏 Chambre",prog:"🏁 Programme",runCol:"Manche",run1:"1re",run2:"2e",inspection:"Reconnaissance",start:"Départ",nightBoth:"Nuits ven → dim",nightFr:"Nuit ven → sam",nightSa:"Nuit sam → dim",roomWith:"avec",roomAlone:"seul·e dans la chambre",noRoom:"pas de chambre",dinner:"🍽 Souper",dinYes:"✓ inscrit·e",dinNo:"pas inscrit·e",
  eve:"Veille",p1:"Avant la course",p2:"1re manche",p3:"2e manche",p4:"Après la course",noTask:"aucune tâche",
  team:"Dans ton équipe",alone:"Personne d'autre n'a la même tâche.",notAssigned:"Tu n'es pas planifié·e ce jour-là. Merci de contacter le CO (bénévoles : Simone Grünig).",
  pickFirst:"Choisis ton nom ci-dessus pour voir ton planning personnel.",overview:"Vue d'ensemble",persons:"personnes",person:"personne",nobody:"Aucune tâche dans cette phase.",
  officialMaps:"Plans officiels",mapsHint:"Le plan officiel des pistes est protégé par le droit d'auteur, il est donc seulement lié.",
  siteMH:"Meiringen-Hasliberg (remontées)",siteWM:"Plan des pistes & ouvert aujourd'hui",sketch:"Croquis schématique",
  sketchDisc:"Pas à l'échelle – emplacement exact : voir le briefing des bénévoles.",gmaps:"Ouvrir dans Google Maps",fisLinks:"Course / FIS",fisEvent:"Détails de l'événement FIS",fisProg:"Invitation & programme (PDF, allemand)",
  okTeam:"Comité d'organisation",allHelpers:"Tous les bénévoles",search:"Rechercher (nom, section)…",call:"📞 Appeler",noResults:"Aucun résultat.",
  footer:"État : {d} · Sous réserve de modifications – le briefing sur place fait foi.",open:"ouvrir",
  gondola:"Télécabine",meet:"Point de rencontre",restaurant:"Restaurant d'altitude",piste:"Piste de course",start:"Départ",finish:"Aire d'arrivée",Freitag:"Vendredi",Samstag:"Samedi"}
};
var PLACES = [
  {m:/reuti/i,q:"Reuti Gondelbahn Hasliberg",n:"Reuti Gondelbahn"},
  {m:/m(ä|a)gisalp/i,q:"Mägisalp Bergrestaurant Hasliberg",n:"Mägisalp Bergrestaurant"},
  {m:/panorama/i,q:"Hotel Panorama Hasliberg",n:"Hotel Panorama Hasliberg"},
  {m:/twing/i,q:"Hotel Twing Hasliberg",n:"Hotel Twing Hasliberg"}
];
var PH = ["eve","p1","p2","p3","p4"];

function store(k,v){try{if(v===undefined)return localStorage.getItem(k);localStorage.setItem(k,v);}catch(e){return null;}}
function esc(s){return String(s==null?"":s).replace(/[&<>"']/g,function(c){return{"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c];});}
function norm(s){return String(s||"").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"");}
var lang = store("lang") || ((navigator.language||"de").slice(0,2));
if(!I18N[lang]) lang="de";
function t(k){return (I18N[lang]&&I18N[lang][k])||I18N.de[k]||k;}
function mapsUrl(q){return "https://www.google.com/maps/search/?api=1&query="+encodeURIComponent(q);}
function placeHtml(p){
  if(!p) return "";
  for(var i=0;i<PLACES.length;i++){ if(PLACES[i].m.test(p)) return '<a href="'+mapsUrl(PLACES[i].q)+'" target="_blank" rel="noopener">'+esc(p)+'</a>'; }
  return esc(p);
}
function timeBadge(z){ if(!z) return ""; return '<span class="badge'+(/^\d\d:\d\d$/.test(z)?"":" txt")+'">'+esc(z)+'</span>'; }
function mins(z){ var m=/^(\d\d):(\d\d)$/.exec(z||""); return m?(+m[1]*60+ +m[2]):(z?2000:3000); }
function phLabel(day,i){ return i===0 ? t("eve")+" ("+t(DATA.days[day].eve)+")" : t(PH[i]); }
function taskKey(s){ return norm(s).replace(/\s+/g," ").trim(); }

var state = {tab: store("tab")||"me", me: store("me")||"", meDay: (new Date().getDay()===0?"so":"sa"), phase:{sa:1,so:1}};
if(!DATA.people[state.me]) state.me="";

function sortedPeople(){ return Object.keys(DATA.people).sort(function(a,b){return DATA.people[a].name.localeCompare(DATA.people[b].name,"de");}); }
function rowOf(day,k){ var r=DATA.days[day].rows; for(var i=0;i<r.length;i++) if(r[i].key===k) return r[i]; return null; }

function applyStatic(){
  document.documentElement.lang = lang;
  document.querySelectorAll("[data-i]").forEach(function(el){ el.textContent = t(el.getAttribute("data-i")); });
  document.querySelectorAll(".lang button").forEach(function(b){ b.setAttribute("aria-pressed", b.dataset.lang===lang); });
  document.getElementById("search").placeholder = t("search");
  document.getElementById("foot").textContent = t("footer").replace("{d}", DATA.built);
  var sel = document.getElementById("who");
  var h = '<option value="">'+esc(t("choose"))+'</option>';
  sortedPeople().forEach(function(k){ h += '<option value="'+esc(k)+'"'+(k===state.me?" selected":"")+'>'+esc(DATA.people[k].name)+'</option>'; });
  sel.innerHTML = h;
}

function renderTabs(){
  document.querySelectorAll("nav button").forEach(function(b){ b.setAttribute("aria-selected", b.dataset.tab===state.tab); });
  ["me","sa","so","map","contacts"].forEach(function(id){ document.getElementById("tab-"+id).hidden = id!==state.tab; });
}

/* Zimmer: gleiche Zimmernummer = gleiches Zimmer («Zimmer 8» = «Zimmer 8 bezahlt 1/2 selbst») */
function roomKey(a){ var m=/zimmer\s*(\d+)/i.exec(a||""); return m ? "z"+m[1] : norm(a).trim(); }
function roomInfo(k,f){
  var acc = DATA.people[k][f];
  if(!acc) return "";
  if(/^kein zimmer$/i.test(acc)) return '<div class="sub">'+esc(t("noRoom"))+'</div>';
  var rk = roomKey(acc), mates = [];
  Object.keys(DATA.people).forEach(function(o){ if(o!==k && DATA.people[o][f] && roomKey(DATA.people[o][f])===rk) mates.push(DATA.people[o].name); });
  mates.sort(function(a,b){return a.localeCompare(b,"de");});
  return '<div class="rname">'+esc(acc.replace(/\s*\(?\s*bezahlt.*$/i,"").replace(/^zimmer/,"Zimmer"))+'</div>'+
    '<div class="sub">'+(mates.length ? esc(t("roomWith"))+' <b>'+mates.map(esc).join(", ")+'</b>' : '<i>'+esc(t("roomAlone"))+'</i>')+'</div>';
}
function roomsHtml(k){
  var fr = roomInfo(k,"accFr"), sa = roomInfo(k,"accSa"), box = function(l,x){ return x ? '<div class="room"><div class="role">'+esc(t(l))+'</div>'+x+'</div>' : ""; };
  if(!fr && !sa) return "";
  return '<div><div class="rtitle">'+esc(t("rooms"))+'</div>'+(fr===sa ? box("nightBoth",fr) : box("nightFr",fr)+box("nightSa",sa))+'</div>';
}

/* Abendessen: nur fuer Personen aus der Helferliste (sonst ist die Anmeldung unbekannt) */
function dinnerHtml(k){
  var p = DATA.people[k], D = DATA.dinner;
  if(p.dinFr===undefined) return "";
  return '<div><div class="rtitle">'+esc(t("dinner"))+'</div>'+
    [["dinFr","Freitag"],["dinSa","Samstag"]].map(function(n){
      return '<div class="room"><div class="role">'+esc(t(n[1]))+' '+timeBadge(D[n[0]])+'</div>'+
        (p[n[0]]?'<div class="rname yes">'+esc(t("dinYes"))+'</div>':'<div class="sub">'+esc(t("dinNo"))+'</div>')+'</div>';
    }).join("")+
    (p.dinFr||p.dinSa?'<div class="place">📍 '+placeHtml(D.place)+'</div>':'')+'</div>';
}

/* Rennprogramm des Tages: Besichtigung und Start je Lauf */
function progHtml(day){
  var P = DATA.days[day].prog;
  if(!Object.keys(P).length) return "";
  var line = function(l,k){ return '<span>'+esc(t(l))+'</span><span>'+(timeBadge(P[k+"1"])||"–")+'</span><span>'+(timeBadge(P[k+"2"])||"–")+'</span>'; };
  return '<div class="card"><div class="rtitle">'+esc(t("prog"))+' · '+esc(t(day==="sa"?"saturday":"sunday"))+'</div><div class="prog">'+
    '<span class="role">'+esc(t("runCol"))+'</span><span class="role">'+esc(t("run1"))+'</span><span class="role">'+esc(t("run2"))+'</span>'+line("inspection","insp")+line("start","start")+'</div></div>';
}

function renderMe(){
  document.querySelectorAll("#meDay button").forEach(function(b){ b.setAttribute("aria-pressed", b.dataset.day===state.meDay); });
  var out = document.getElementById("meOut");
  if(!state.me){ out.innerHTML = '<div class="card empty-state">'+esc(t("pickFirst"))+'</div>'; return; }
  var p = DATA.people[state.me], day = state.meDay, r = rowOf(day, state.me);
  var h = '<div class="card"><p class="who">'+esc(p.name)+'</p>';
  var sek = (r && r.sektion) || p.sektion;
  if(sek) h += '<div class="sub">'+esc(sek)+'</div>';
  var chips = "";
  if(r && r.funk) chips += '<span class="chip info">'+esc(t("radio"))+'</span>';
  if(r && r.jury) chips += '<span class="chip info">'+esc(t("radioJury"))+'</span>';
  if(chips) h += '<div class="chips">'+chips+'</div>';
  var duo = roomsHtml(state.me) + dinnerHtml(state.me);
  if(duo) h += '<div class="rooms duo">'+duo+'</div>';
  h += '</div>' + progHtml(day);
  if(!r){ out.innerHTML = h + '<div class="note">'+esc(t("notAssigned"))+'</div>'; return; }
  h += '<div class="card"><ol class="tl">';
  r.phases.forEach(function(ph,i){
    var has = ph.task||ph.place||ph.time;
    h += '<li class="'+(has?"":"empty")+'"><div class="ph">'+esc(phLabel(day,i))+' '+timeBadge(ph.time)+'</div>'+
      '<div class="task">'+(ph.task?esc(ph.task):esc(t("noTask")))+'</div>'+
      (ph.place?'<div class="place">📍 '+placeHtml(ph.place)+'</div>':'')+'</li>';
  });
  h += '</ol></div>';
  h += '<h3>'+esc(t("team"))+'</h3><div class="card">';
  var any=false;
  r.phases.forEach(function(ph,i){
    if(!ph.task) return;
    var k = taskKey(ph.task), mates=[];
    DATA.days[day].rows.forEach(function(o){ if(o.key!==r.key && taskKey(o.phases[i].task)===k) mates.push(o.key); });
    h += '<div class="role">'+esc(phLabel(day,i))+'</div><div class="sub">'+esc(ph.task)+'</div>';
    if(mates.length){ any=true; h += '<div class="chips">'+mates.map(plainChip).join("")+'</div>'; }
    else h += '<div class="sub" style="font-style:italic">'+esc(t("alone"))+'</div>';
  });
  h += '</div>';
  out.innerHTML = h;
}

function plainChip(k){ return nameChip(k,true); }
function nameChip(k,plain){
  var p = DATA.people[k]; if(!p) return "";
  if(plain) return '<span class="chip">'+esc(p.name)+'</span>';
  return '<button class="chip'+(k===state.me?" me":"")+'" data-person="'+esc(k)+'">'+esc(p.name)+'</button>';
}

function renderDay(day){
  var el = document.getElementById("tab-"+day), ph = state.phase[day];
  var h = '<h2>'+esc(t(day==="sa"?"saturday":"sunday"))+' · '+esc(t("overview"))+'</h2>'+progHtml(day)+'<div class="pills" role="group">';
  PH.forEach(function(x,i){ h += '<button data-phase="'+i+'" data-pday="'+day+'" aria-pressed="'+(i===ph)+'">'+esc(phLabel(day,i))+'</button>'; });
  h += '</div>';
  var groups = {}, order=[];
  DATA.days[day].rows.forEach(function(r){
    var x = r.phases[ph]; if(!x.task) return;
    var g = taskKey(x.task)+"|"+norm(x.place)+"|"+x.time;
    if(!groups[g]){ groups[g]={task:x.task,place:x.place,time:x.time,keys:[]}; order.push(g); }
    groups[g].keys.push(r.key);
  });
  order.sort(function(a,b){ var A=groups[a],B=groups[b]; return mins(A.time)-mins(B.time) || A.task.localeCompare(B.task,"de"); });
  if(!order.length) h += '<div class="card empty-state">'+esc(t("nobody"))+'</div>';
  order.forEach(function(g){
    var G = groups[g], mine = G.keys.indexOf(state.me)>=0;
    h += '<div class="card grp'+(mine?" mine":"")+'"><div class="gh">'+timeBadge(G.time)+'<div class="gt">'+esc(G.task)+'</div></div>'+
      (G.place?'<div class="place">📍 '+placeHtml(G.place)+'</div>':'')+
      '<div class="chips">'+G.keys.map(nameChip).join("")+'</div>'+
      '<div class="count" style="margin-top:6px">'+G.keys.length+' '+esc(t(G.keys.length===1?"person":"persons"))+'</div></div>';
  });
  el.innerHTML = h;
}

function renderMap(){
  var L = function(k){return esc(t(k));};
  var h = '<h2>'+L("tabMap")+'</h2><div class="card"><h3 style="margin-top:0">'+L("officialMaps")+'</h3>'+
   '<a class="btn" href="https://www.meiringen-hasliberg.ch" target="_blank" rel="noopener">🚡 '+L("siteMH")+'</a>'+
   '<a class="btn" href="https://en.meiringen-hasliberg.ch/Infos/heute-offen" target="_blank" rel="noopener">🗺 '+L("siteWM")+'</a>'+
   '<div class="disc">'+L("mapsHint")+'</div></div>';
  h += '<div class="card"><h3 style="margin-top:0">'+L("sketch")+'</h3>'+sketch()+'<div class="disc">⚠️ '+L("sketchDisc")+'</div></div>';
  h += '<div class="card maplinks"><h3 style="margin-top:0">'+L("gmaps")+'</h3>';
  PLACES.forEach(function(p){ h += '<a href="'+mapsUrl(p.q)+'" target="_blank" rel="noopener">📍 '+esc(p.n)+'<span>'+L("open")+' ↗</span></a>'; });
  h += '</div><div class="card"><h3 style="margin-top:0">'+L("fisLinks")+'</h3>'+
   '<a class="btn sec" href="https://www.fis-ski.com/DB/general/event-details.html?sectorcode=AL&eventid=63524&seasoncode=2027" target="_blank" rel="noopener">🏁 '+L("fisEvent")+'</a>'+
   '<a class="btn sec" href="ausschreibung-2027.pdf" target="_blank" rel="noopener">📄 '+L("fisProg")+'</a></div>';
  document.getElementById("tab-map").innerHTML = h;
}

function sketch(){
  var L = function(k){return esc(t(k));};
  var st = function(x,y,r){return '<circle cx="'+x+'" cy="'+y+'" r="'+(r||5)+'" fill="#fff" stroke="#002B5C" stroke-width="2.5"/>';};
  var tx = function(x,y,s,o){o=o||{};return '<text x="'+x+'" y="'+y+'" font-size="'+(o.fs||11)+'" fill="'+(o.c||"#14213D")+'"'+(o.b===false?'':' font-weight="700"')+(o.a?' text-anchor="'+o.a+'"':'')+'>'+s+'</text>';};
  return '<svg class="sketch" viewBox="0 0 360 300" role="img" aria-label="'+L("sketch")+'">'+
  '<defs><linearGradient id="sky" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#DCE8F6"/><stop offset=".45" stop-color="#EEF4FB"/><stop offset="1" stop-color="#fff"/></linearGradient></defs>'+
  '<rect width="360" height="300" rx="12" fill="url(#sky)"/>'+
  /* Bergkette */
  '<path d="M0 70 L30 48 L60 62 L95 40 L118 18 L140 34 L165 12 L190 36 L230 52 L262 40 L300 22 L330 34 L360 28 L360 300 L0 300Z" fill="#fff" stroke="#C7D9F0" stroke-width="2" stroke-linejoin="round"/>'+
  '<path d="M0 262 Q180 246 360 266 L360 300 L0 300Z" fill="#E3EDF9"/>'+
  /* Gipfel */
  tx(30,40,"Hochstollen",{fs:8.5,c:"#5B6B82",a:"middle",b:false})+
  tx(140,10,"Glogghüs",{fs:8.5,c:"#5B6B82",a:"middle",b:false})+
  /* Bahn links: Twing - Lischen - Kaeserstatt (Orientierung) */
  '<path d="M44 222 L50 176 L56 130" stroke="#8EB4E3" stroke-width="2" fill="none"/>'+
  '<g fill="#8EB4E3"><circle cx="44" cy="222" r="3.5"/><circle cx="50" cy="176" r="3.5"/><circle cx="56" cy="130" r="3.5"/></g>'+
  tx(52,236,"Twing",{fs:9,c:"#5B6B82",a:"middle"})+tx(58,180,"Lischen",{fs:9,c:"#5B6B82",b:false})+tx(63,134,"Käserstatt",{fs:9,c:"#5B6B82",b:false})+
  /* Skilift M (gestrichelt), links der Rennpiste */
  '<path d="M200 62 L282 34" stroke="#002B5C" stroke-width="1.5" stroke-dasharray="4 3" fill="none"/>'+
  tx(236,44,"M",{fs:9,c:"#002B5C",a:"end"})+
  /* Rennpiste Nr. 16 (gelb), zwischen Skilift M und Nordpol-Bahn */
  '<path d="M288 52 C270 58 254 60 240 66 C228 70 220 72 212 76" stroke="#FFD52E" stroke-width="16" fill="none" stroke-linecap="round" opacity=".55"/>'+
  '<path d="M288 52 C270 58 254 60 240 66 C228 70 220 72 212 76" stroke="#F2B800" stroke-width="7" fill="none" stroke-linecap="round"/>'+
  '<path d="M288 52 C270 58 254 60 240 66 C228 70 220 72 212 76" stroke="#E8590C" stroke-width="2" fill="none" stroke-dasharray="5 4"/>'+
  '<g><circle cx="252" cy="61" r="8" fill="#E8590C"/>'+tx(252,65,"16",{fs:9,c:"#fff",a:"middle"})+'</g>'+
  '<g><rect x="292" y="30" width="40" height="16" rx="4" fill="#1F5FAD"/>'+tx(312,42,L("start"),{fs:10,c:"#fff",a:"middle"})+'</g>'+
  '<path d="M298 46 L290 51" stroke="#1F5FAD" stroke-width="1.5"/>'+
  '<g><rect x="170" y="106" width="94" height="18" rx="4" fill="#1F5FAD"/>'+tx(217,119,"🏁 "+L("finish"),{fs:10,c:"#fff",a:"middle"})+'</g>'+
  '<path d="M210 106 L212 82" stroke="#1F5FAD" stroke-width="1.5"/>'+
  tx(352,132,L("piste"),{fs:10,c:"#B8860B",a:"end"})+tx(352,144,"Nr. 16 Skirennzentrum",{fs:8.5,c:"#5B6B82",b:false,a:"end"})+
  /* Hauptlinie: Meiringen - Reuti - Bidmi - Maegisalp - Alpen tower */
  '<g stroke="#002B5C" stroke-width="2.5" fill="none" stroke-linecap="round"><path d="M150 250 L178 186"/><path d="M178 186 L128 140"/><path d="M128 140 L146 98"/><path d="M146 98 L334 74"/></g>'+
  st(150,250,5)+st(178,186,6)+st(128,140,5)+st(146,98,6)+st(334,74,5)+
  tx(160,262,"Meiringen")+tx(160,273,"Alpbach",{fs:9,c:"#5B6B82",b:false})+
  tx(188,190,"Reuti")+tx(188,202,L("gondola"),{fs:9,c:"#5B6B82",b:false})+
  tx(118,144,"Bidmi",{a:"end"})+
  tx(138,96,"Mägisalp",{a:"end"})+tx(138,107,L("restaurant"),{fs:9,c:"#5B6B82",a:"end",b:false})+
  tx(352,94,"Alpen tower",{fs:9.5,a:"end"})+tx(352,104,"Planplatten 2250 m",{fs:8,c:"#5B6B82",a:"end",b:false})+
  '<g transform="rotate(-7.3 262 79)">'+tx(262,79,"17 Nordpol",{fs:8,c:"#5B6B82",b:false})+'</g>'+
  /* Treffpunkt */
  '<g><rect x="186" y="208" width="156" height="22" rx="11" fill="#002B5C"/>'+tx(264,223,"📍 "+L("meet")+" 07:25",{fs:10,c:"#fff",a:"middle"})+'</g>'+
  '</svg>';
}


function renderContacts(){
  var h="";
  DATA.ok.forEach(function(g){
    h += '<div class="role">'+esc(g.role)+'</div>';
    g.members.forEach(function(m){
      h += '<div class="row"><div class="rn"><b>'+esc(m.name)+'</b>'+(m.phone?'<span class="sub">'+esc(m.phone)+'</span>':'')+'</div>'+
        (m.tel?'<a class="btn sm" href="tel:'+esc(m.tel)+'">'+esc(t("call"))+'</a>':'')+'</div>';
    });
  });
  document.getElementById("okList").innerHTML = h;
  renderHelpers();
}

function renderHelpers(){
  var q = norm(document.getElementById("search").value).trim(), h="", n=0;
  sortedPeople().forEach(function(k){
    var p = DATA.people[k];
    if(q && norm(p.name+" "+p.sektion).indexOf(q)<0) return;
    n++;
    h += '<div class="row"><div class="rn"><b>'+esc(p.name)+'</b><span class="sub">'+
      (p.sa?'<span class="tag">'+esc(t("saturday").slice(0,2))+'</span>':'')+(p.so?'<span class="tag">'+esc(t("sunday").slice(0,2))+'</span>':'')+
      esc(p.sektion)+'</span></div>'+(p.tel?'<a class="btn sm" href="tel:'+esc(p.tel)+'">'+esc(t("call"))+'</a>':'')+'</div>';
  });
  document.getElementById("helperList").innerHTML = n ? h : '<div class="empty-state">'+esc(t("noResults"))+'</div>';
}

function renderAll(){ applyStatic(); renderTabs(); renderMe(); renderDay("sa"); renderDay("so"); renderMap(); renderContacts(); }

document.addEventListener("click", function(e){
  var b = e.target.closest("button"); if(!b) return;
  if(b.dataset.tab){ state.tab=b.dataset.tab; store("tab",state.tab); renderTabs(); window.scrollTo(0,0); return; }
  if(b.dataset.lang){ lang=b.dataset.lang; store("lang",lang); renderAll(); return; }
  if(b.dataset.day){ state.meDay=b.dataset.day; renderMe(); return; }
  if(b.dataset.phase){ state.phase[b.dataset.pday]=+b.dataset.phase; renderDay(b.dataset.pday); return; }
  if(b.dataset.person){
    var k=b.dataset.person, d=state.tab; state.me=k; store("me",k);
    if(d==="sa"||d==="so") state.meDay=d;
    state.tab="me"; store("tab","me"); renderAll(); window.scrollTo(0,0);
  }
});
document.getElementById("who").addEventListener("change", function(e){ state.me=e.target.value; store("me",state.me); renderMe(); renderDay("sa"); renderDay("so"); });
document.getElementById("search").addEventListener("input", renderHelpers);
renderAll();
</script>
</body>
</html>
"""

if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--xlsx", type=Path, default=DEFAULT_XLSX, help="Pfad zur Excel-Datei")
    ap.add_argument("--no-phones", action="store_true", help="Telefonnummern nicht veroeffentlichen")
    ap.add_argument("--stand", help="Datum fuer «Stand:» im Footer (Standard: heute)")
    a = ap.parse_args()
    if not a.xlsx.exists():
        sys.exit(f"Excel-Datei nicht gefunden: {a.xlsx}")
    build(a.xlsx, a.no_phones, a.stand)
