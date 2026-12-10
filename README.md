# GRIS_FT – Forschungsinformationen 2026 (LEIZA GRIS)

Arbeitsrepo zum manuellen Nachtragen meiner 2026er Einträge im Research Information System (GRIS).

## Inhalt

| Pfad | Zweck |
|---|---|
| `data/gris_export.bib` | BibTeX-Export aus GRIS (Stand 2026-12-09, 269 Einträge) |
| `data/gris_2026_stand.yaml` | Alle 14 Einträge mit Jahr 2026, die **schon** in GRIS sind (inkl. Ressourcentyp, Flags, Webanzeige) |
| `data/neu_2026.yaml` | Sammlung der **noch fehlenden** 2026er Einträge |
| `data/masken.yaml` | GRIS-Masken pro Ressourcentyp (Feldreihenfolge, Pflichtfelder, Kategorien-Baum) aus Screenshots |
| `data/gris_alle.json` | Alle 269 GRIS-Einträge strukturiert (Typ, Jahr, Flags, Access, DOI) |
| `docs/index.html` | Filterbare Übersicht (Jahr, Typ, Flag, Access, DOI, Volltext, Matrix Jahr x Typ, CSV-Export) |
| `py/build_overview.py` | Baut JSON und HTML neu: `pdftotext Research_Information_System.pdf data\\_raw.txt && python py\\build_overview.py` |
| `py/build_neu.py` | Baut `docs/neu.html` (Nachtragsliste 2026 nach Kategorien, Kacheln/Tabelle, cmd-Befehle): `python py\\build_neu.py` |
| `data/export/FlorianThiery/` | **Hier die frischen GRIS-Exporte ablegen** (`gris.bib`, `Research_Information_System.xlsx`), vorhandene Dateien einfach ersetzen. Weitere Personen: eigener Ordner je Person, z. B. `data/export/AllardMees/` |
| `data/personen.yaml` | Personen der Gesamtansicht (Ordnername = id, Kürzel, Name); `hauptperson: true` hat Validator und `neu.html` |
| `py/personen.py` | Übernimmt die Exporte weiterer Personen (ohne Validierung) in die Gesamtansicht `docs/index.html` |
| `data/personen/` | Daraus erzeugte Bestände je weitere Person (`<id>.json`) |
| `py/abgleich.py` | **Entscheidungsschleife**: Abweichungen zwischen Original (DOI-Metadaten), Soll (`neu_2026.yaml`) und GRIS einzeln entscheiden → `data/abgleich.yaml` |
| `py/validate.py` | **Validator**: neuer BibTeX/PDF/Excel-Export gegen Bestand und `neu_2026.yaml` prüfen (neu/entfernt/geändert, angekommen/fehlt noch, Feldkontrolle) → `docs/validierung.html` |
| `data/erfasst.json` | Vom Validator geführt: welche Nachträge laut Export in GRIS angekommen sind |
| `py/fetch_repo_meta.py` | Holt GitHub-Metadaten für URLs in `neu_2026.yaml` nach `data/repo_meta.json` |

## Ablauf

1. Fehlende Sachen sammeln → `data/neu_2026.yaml` (oder im Chat nennen, ich trage ein).
2. Masken-Screenshots pro Ressourcentyp (z. B. Daten/Software) liefern.
3. Pro Typ wird eine HTML-Seite erzeugt: eine Kachel je Eintrag, Felder in der Reihenfolge der GRIS-Maske zum Abtippen/Kopieren.

## Konventionen

- Ressourcentypen wie in GRIS (Daten/Software, Vortrag, Publikation, …).
- Autor*innen in der Reihenfolge der Veröffentlichung.
- `status: pruefen` in `gris_2026_stand.yaml` markiert Auffälligkeiten im Bestand (Tippfehler, Ligaturen).

## Befehle (Windows cmd, je eine Zeile)

**Schnellübersicht** (Details und die Befehle selbst folgen darunter)

| Ich will … | Befehl-Abschnitt |
|---|---|
| nachtragbare Einträge ansehen | „Seiten lokal öffnen“ (`docs\neu.html`, `docs\index.html`) |
| `neu_2026.yaml` geändert, Seite neu bauen | „Nachtragsseite neu bauen“ |
| eigenen neuen GRIS-Export prüfen | „Neuen GRIS-Export prüfen (Validator)“ |
| eigenen Export als Bestand übernehmen + pushen | „Export prüfen und als neuen Bestand übernehmen“ |
| Export einer weiteren Person (z. B. Allard) in die Gesamtansicht | „Weitere Person in die Gesamtansicht“ |


Immer im Repo-Ordner `C:\git\GRIS_FT` arbeiten.

**Neuesten Stand holen**

```
cd /d C:\git\GRIS_FT && git pull
```

**Repo-Metadaten (GitHub) holen** (optional mit Token gegen das Rate-Limit: vorher `set GITHUB_TOKEN=ghp_DEINTOKEN&&`)

```
pip install pyyaml requests openpyxl && python py\fetch_repo_meta.py
```

**Nachtragsseite neu bauen** (nach Änderungen an `data/neu_2026.yaml` oder `data/masken.yaml`)

```
python py\build_neu.py
```

**Alles in einer Zeile: holen, Metadaten, Seite bauen**

```
cd /d C:\git\GRIS_FT && git pull && pip install pyyaml requests openpyxl && python py\fetch_repo_meta.py && python py\build_neu.py
```

**Neuen GRIS-Export prüfen (Validator)** – die beiden Exportdateien aus GRIS in `data\export\FlorianThiery\` ersetzen (`gris.bib` und `Research_Information_System.xlsx`, optional `Research_Information_System.pdf`), dann:

```
cd /d C:\git\GRIS_FT && python py\validate.py && start docs\validierung.html
```

**Export prüfen und als neuen Bestand übernehmen** (aktualisiert `gris_export.bib`, `gris_alle.json`, `index.html`, `erfasst.json`, `neu.html`) und ins Repo schieben

```
cd /d C:\git\GRIS_FT && python py\validate.py --uebernehmen && git add -A && git commit -m "GRIS: Stand aktualisiert" && git push
```

### Abweichungen entscheiden (GRIS ist am Ende die Wahrheit, aber nur nach Bestätigung)

Der Validator vergleicht drei Quellen: **Original** (Titel/Autor*innen/Jahr aus den DOI-Metadaten, nur mit `--original`, braucht Internet), **Soll** (`data/neu_2026.yaml`) und **GRIS** (Export). Was in GRIS steht, gilt nicht automatisch als richtig. Jede Abweichung wird einzeln entschieden:

- `g` GRIS stimmt: das YAML wird angepasst (Access, Jahr, Typ, DOI, Flags automatisch, sonst von Hand). Bei Abweichungen vom Original heißt es: bewusst akzeptiert.
- `o` Original/Soll stimmt: in GRIS korrigieren und neu exportieren. Der Eintrag bleibt „entschieden, Umsetzung offen“, bis der Export passt.
- Eine Entscheidung gilt nur, solange der GRIS-Wert gleich bleibt. Ändert er sich anders, ist die Abweichung wieder offen.

```
cd /d C:\git\GRIS_FT && python py\validate.py --original && python py\abgleich.py && python py\validate.py && start docs\validierung.html
```


Dateien aus einem anderen Ordner gehen auch: `python py\validate.py C:\Pfad\gris.txt C:\Pfad\Research_Information_System.xlsx`

**Weitere Person in die Gesamtansicht** (z. B. Allard Mees: `Research_Information_System.xlsx`, optional `gris.bib` nach `data\export\AllardMees\` legen; Einträge mit gleichem Titel und Jahr werden zu einem Eintrag mit mehreren Personen zusammengeführt) und ins Repo schieben

```
cd /d C:\git\GRIS_FT && git pull && python py\personen.py && git add -A && git commit -m "GRIS: Personen aktualisiert" && git push
```

Neue Person: Eintrag in `data\personen.yaml` ergänzen (id = Ordnername, Kürzel, Name) und Ordner anlegen.

**GRIS-Gesamtübersicht aus dem PDF neu bauen** (Sonderfall: BibTeX nach `data\gris_export.bib` kopieren; Achtung: ersetzt `gris_alle.json` durch den PDF-Stand, normalerweise stattdessen `validate.py --uebernehmen` mit der xlsx nehmen)

```
pdftotext Research_Information_System.pdf data\_raw.txt && python py\build_overview.py
```

**Änderungen ins Repo schieben**

```
git add -A && git commit -m "GRIS: neue Einträge 2026" && git push
```

**Seiten lokal öffnen**

```
start docs\neu.html
start docs\index.html
start docs\validierung.html
```

## Validator

`py/validate.py` erwartet mindestens eine Datei; PDF braucht `pdftotext` (Poppler) im PATH, sonst vorher `pdftotext … data\_raw.txt` ausführen und die Textdatei übergeben.

- **Neu / entfernt / geändert** gegenüber dem letzten übernommenen Stand (BibTeX gegen `gris_export.bib`, PDF/Excel gegen `gris_alle.json`). Ein deutlich kleinerer Upload (< 80 %) gilt als Teilexport, „entfernt“ wird dann nicht bewertet.
- **Nachtragsliste**: jeder Eintrag aus `neu_2026.yaml` wird über DOI, Titel, Titelkopf oder ähnlichen Titel gefunden und feldweise geprüft (Jahr, Typ, DOI, Autor*innen-Reihenfolge, Access, Flags, Veranstaltung). Status: *angekommen*, *prüfen* (Abweichung) oder *fehlt noch*. Abweichende DOIs gelten nur als Hinweis (Concept- vs. Versions-DOI).
- **Bestand 2026** (`gris_2026_stand.yaml`) muss vollständig bleiben.
- **BibTeX ↔ PDF** werden gegeneinander geprüft, wenn beide hochgeladen werden; zusätzlich Hinweise auf doppelte Cite-Keys und Einträge ohne Jahr.
- **Excel ist die sauberste Quelle** (Jahr und Webanzeige stehen in eigenen Spalten, das PDF-Parsing hat dort Sonderfälle). Bevorzugt `Research_Information_System.xlsx` verwenden.
- **Excel/CSV**: Kopfzeile wird automatisch gesucht (Spalten wie Ressourcentyp, Zitation, Titel, Jahr, DOI, Autor, Access, Webanzeige).
- Mit `--uebernehmen` werden angekommene Nachträge in `data/erfasst.json` festgehalten; in `neu.html` erscheinen sie dann mit ✔, bei Abweichungen als „in GRIS prüfen“.
