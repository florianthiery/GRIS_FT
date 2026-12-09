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
| `py/fetch_repo_meta.py` | Holt GitHub-Metadaten für URLs in `neu_2026.yaml` nach `data/repo_meta.json` |

## Ablauf

1. Fehlende Sachen sammeln → `data/neu_2026.yaml` (oder im Chat nennen, ich trage ein).
2. Masken-Screenshots pro Ressourcentyp (z. B. Daten/Software) liefern.
3. Pro Typ wird eine HTML-Seite erzeugt: eine Kachel je Eintrag, Felder in der Reihenfolge der GRIS-Maske zum Abtippen/Kopieren.

## Konventionen

- Ressourcentypen wie in GRIS (Daten/Software, Vortrag, Publikation, …).
- Autor*innen in der Reihenfolge der Veröffentlichung.
- `status: pruefen` in `gris_2026_stand.yaml` markiert Auffälligkeiten im Bestand (Tippfehler, Ligaturen).
