# GRIS_FT – Forschungsinformationen 2026 (LEIZA GRIS)

Arbeitsrepo zum manuellen Nachtragen meiner 2026er Einträge im Research Information System (GRIS): Nachtragsliste in der Reihenfolge der GRIS-Masken, Validierung gegen den GRIS-Export und eine Gesamtübersicht über alle Einträge (auch weiterer Personen).

## Seiten (docs/)

| Seite | Inhalt |
|---|---|
| `docs/neu.html` | **Noch nachzutragen**: Einträge nach Ressourcentyp, Felder in der Reihenfolge der GRIS-Maske zum Kopieren, Status (grün in GRIS / orange prüfen / rot fehlt), Kategorie |
| `docs/validierung.html` | **Validierung** des letzten Exports: angekommen / prüfen / entschieden / fehlt noch, mit Filtern |
| `docs/index.html` | **Gesamtübersicht** aller GRIS-Einträge: Filter (Jahr, Gruppe, Typ, Autor*in, Access, Flags, Kategorie …), Matrix Jahr × Typ, CSV |

## Dateien

| Pfad | Zweck |
|---|---|
| `data/export/FlorianThiery/` | **Hier die frischen GRIS-Exporte ablegen** (`gris.bib` und `Research_Information_System.xlsx`), vorhandene Dateien ersetzen. Weitere Personen: eigener Ordner je Person (z. B. `data/export/AllardMees/`) |
| `data/neu_2026.yaml` | Soll: alle 2026er Nachträge (Felder, Kategorien, Flags, Access …) |
| `data/gris_2026_stand.yaml` | Die 2026er Einträge, die schon vor dem Nachtragen in GRIS waren |
| `data/masken.yaml` | GRIS-Masken je Ressourcentyp (Feldreihenfolge, Pflichtfelder, Kategorien-Baum) |
| `data/gris_alle.json`, `data/gris_export.bib` | Zuletzt übernommener Stand (Basis für „neu / entfernt / geändert“) |
| `data/erfasst.json` | Vom Validator geführt: welche Nachträge in GRIS angekommen sind |
| `data/abgleich.yaml` | Entscheidungen aus `py/abgleich.py` (entsteht bei der ersten Entscheidung) |
| `data/original_cache.json` | Cache der DOI-Metadaten (entsteht mit `--original`) |
| `data/personen.yaml`, `data/personen/` | Personen der Gesamtansicht und deren Bestände |
| `data/repo_meta.json` | GitHub-Metadaten für Software-Einträge (von `py/fetch_repo_meta.py`) |

## Skripte (py/)

| Skript | Zweck |
|---|---|
| `validate.py` | Validator: Export gegen Bestand und `neu_2026.yaml`; `--uebernehmen` übernimmt den Export als neuen Bestand; `--original` prüft zusätzlich gegen DOI-Metadaten |
| `abgleich.py` | Entscheidungsschleife für Abweichungen (Original / Soll / GRIS) |
| `build_neu.py` | Baut `docs/neu.html` |
| `build_overview.py` | Baut `docs/index.html` aus `gris_alle.json` und `data/personen/*.json` |
| `personen.py` | Übernimmt Exporte weiterer Personen (ohne Validierung) |
| `fetch_repo_meta.py` | Holt GitHub-Metadaten für URLs in `neu_2026.yaml` |
| `kategorien.py` | Kategorie-Zuordnung aus `neu_2026.yaml` (für alle drei Seiten) |

## Befehle (Windows cmd, jeweils eine Zeile)

**Einmalig / bei neuen Einträgen in `neu_2026.yaml`: Metadaten holen und Nachtragsliste bauen**

```
cd /d C:\git\GRIS_FT && git pull && pip install pyyaml requests openpyxl && python py\fetch_repo_meta.py && python py\build_neu.py
```

**Neuen GRIS-Export prüfen** (beide Dateien in `data\export\FlorianThiery\` ersetzen)

```
cd /d C:\git\GRIS_FT && python py\validate.py && start docs\validierung.html
```

**Export prüfen, als neuen Bestand übernehmen und ins Repo schieben** (aktualisiert `gris_export.bib`, `gris_alle.json`, `index.html`, `erfasst.json`, `neu.html`)

```
cd /d C:\git\GRIS_FT && git pull && python py\validate.py --uebernehmen && git add -A && git commit -m "Validierung" && git push
```

**Weitere Person aktualisieren** (Export in `data\export\<Person>\` ablegen; neue Person zuerst in `data\personen.yaml` eintragen)

```
cd /d C:\git\GRIS_FT && git pull && python py\personen.py && git add -A && git commit -m "GRIS: Personen aktualisiert" && git push
```

**Nur die Gesamtübersicht neu bauen**

```
cd /d C:\git\GRIS_FT && python py\build_overview.py
```

**Seiten lokal öffnen**

```
start docs\neu.html
start docs\validierung.html
start docs\index.html
```

## Abweichungen entscheiden (GRIS ist am Ende die Wahrheit, aber nur nach Bestätigung)

Der Validator vergleicht **Original** (Titel/Autor*innen/Jahr aus den DOI-Metadaten, nur mit `--original`, braucht Internet), **Soll** (`data/neu_2026.yaml`) und **GRIS** (Export). Was in GRIS steht, gilt nicht automatisch als richtig. Jede Abweichung wird einzeln entschieden:

- `g` GRIS stimmt: das YAML wird angepasst (Access, Jahr, Typ, DOI, Flags automatisch, sonst von Hand). Bei Abweichungen vom Original heißt es: bewusst akzeptiert.
- `o` Original/Soll stimmt: in GRIS korrigieren und neu exportieren. Der Eintrag bleibt „entschieden, Umsetzung offen“, bis der Export passt.
- Eine Entscheidung gilt nur, solange der GRIS-Wert gleich bleibt. Ändert er sich anders, ist die Abweichung wieder offen.

```
cd /d C:\git\GRIS_FT && git pull && python py\validate.py --original && python py\abgleich.py && python py\validate.py && start docs\validierung.html
```

## Validator im Detail

- **Eingabe**: `gris.bib` und `Research_Information_System.xlsx` (Excel ist die sauberste Quelle: Jahr, Typ und Webanzeige stehen in eigenen Spalten). Alternativ eigene Pfade: `python py\validate.py C:\Pfad\gris.bib C:\Pfad\Research_Information_System.xlsx`. CSV geht auch. PDF wird nicht mehr unterstützt.
- **Neu / entfernt / geändert** gegenüber dem letzten übernommenen Stand. Titelgleiche Einträge (z. B. Vortrag und Poster) werden nach Inhalt, Jahr und Typ gepaart, nicht nach Zeilenreihenfolge. Ein deutlich kleinerer Upload (< 80 %) gilt als Teilexport, „entfernt“ wird dann nicht bewertet.
- **Nachtragsliste**: jeder Eintrag aus `neu_2026.yaml` wird über DOI, Titel, Titelkopf oder ähnlichen Titel gefunden und feldweise geprüft (Jahr, Typ, DOI, Autor*innen-Reihenfolge, Herausgeber*innen, Access, Flags, bei Vorlesungen Einrichtung/Ort und Semester). Status: *angekommen*, *prüfen*, *entschieden* oder *fehlt noch*. Abweichende DOIs gelten nur als Hinweis (Concept- vs. Versions-DOI).
- **Bestand 2026** (`gris_2026_stand.yaml`) muss vollständig bleiben.
- **BibTeX ↔ Excel** werden gegeneinander geprüft; zusätzlich Hinweise auf doppelte Cite-Keys und Einträge ohne Jahr.
- **Flags** (peer-reviewed, invited, international) werden außer bei Veranstaltungen geprüft; „Internationale Beteiligung“ einer Veranstaltung steht nicht im Export.
- **Kategorien** stehen nicht im GRIS-Export; sie sind nur für die Einträge aus `neu_2026.yaml` bekannt und werden dort nicht gegen GRIS geprüft.
- Mit `--uebernehmen` werden angekommene Nachträge in `data/erfasst.json` festgehalten; in `neu.html` erscheinen sie dann grün, bei Abweichungen orange.
