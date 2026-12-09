#!/usr/bin/env python3
"""data/neu_2026.yaml (+ optional data/repo_meta.json) -> docs/neu.html

Windows cmd, im Repo-Root (eine Zeile):
    python py\\build_neu.py
"""
import json
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parent.parent
KATEGORIEN = ["Daten/Software", "Vortrag", "Publikation", "Lehre", "Gutachten",
              "Organisation/Durchführung", "Sonstiges"]
# GRIS-Untertypen (aus dem Bestand) -> Kategorie der Maske
UNTERTYP = {
    "Konferenzbeitrag": "Vortrag", "Posterpräsentation": "Vortrag", "Beitrag nicht auf Konferenz": "Vortrag",
    "Zeitschriftenaufsatz": "Publikation", "Beitrag im Sammelwerk": "Publikation",
    "Arbeits- und Diskussionspapier": "Publikation", "Herausgeberschaft": "Publikation",
    "Veranstaltung": "Organisation/Durchführung", "Vorlesung": "Lehre",
}
PFLICHT = {"Daten/Software": ["titel", "autoren", "jahr", "doi_oder_url"]}
DEFAULT_PFLICHT = ["titel", "autoren", "jahr"]

CMDS = [
    ("Neuesten Stand holen", "cd /d C:\\pfad\\zu\\GRIS_FT && git pull"),
    ("Repo-Metadaten (GitHub) holen", "pip install pyyaml requests && python py\\fetch_repo_meta.py"),
    ("Diese Seite neu bauen", "python py\\build_neu.py"),
    ("Alles in einer Zeile: holen, Metadaten, Seite bauen",
     "git pull && pip install pyyaml requests && python py\\fetch_repo_meta.py && python py\\build_neu.py"),
    ("GRIS-Gesamtübersicht neu bauen (nach neuem BibTeX/PDF-Export)",
     "pdftotext Research_Information_System.pdf data\\_raw.txt && python py\\build_overview.py"),
    ("Änderungen ins Repo schieben",
     "git add -A && git commit -m \"GRIS: neue Einträge 2026\" && git push"),
    ("Seite lokal öffnen", "start docs\\neu.html"),
]


def autoren_gris(a):
    """GRIS/Chicago: 'Thiery, Florian, and Allard Mees'."""
    if not a:
        return ""
    first = a[0].rsplit(" ", 1)
    out = [f"{first[1]}, {first[0]}" if len(first) == 2 else a[0]] + list(a[1:])
    if len(out) == 1:
        return out[0]
    if len(out) == 2:
        return f"{out[0]}, and {out[1]}"
    return ", ".join(out[:-1]) + f", and {out[-1]}"


def zitat(e):
    parts = [autoren_gris(e.get("autoren", [])) + "." if e.get("autoren") else "",
             f"{e.get('jahr', '')}.", f"{e.get('titel', '')}."]
    if e.get("version"):
        parts[-1] = f"{e['titel']} ({e['version']})."
    if e.get("doi"):
        parts.append(f"doi: https://doi.org/{e['doi']}.")
    if e.get("url"):
        parts.append(e["url"])
    return " ".join(p for p in parts if p)


def main():
    eintraege = yaml.safe_load((ROOT / "data" / "neu_2026.yaml").read_text(encoding="utf-8"))["eintraege"] or []
    meta_p = ROOT / "data" / "repo_meta.json"
    meta = json.loads(meta_p.read_text(encoding="utf-8")) if meta_p.exists() else {}
    for e in eintraege:
        m = meta.get(e["id"], {})
        e["kategorie"] = e["typ"] if e["typ"] in KATEGORIEN else UNTERTYP.get(e["typ"], "Sonstiges")
        if m:
            e.setdefault("lizenz", "")
            e["lizenz"] = e.get("lizenz") or m.get("lizenz") or ""
            if not e.get("version") and m.get("releases"):
                e["version"] = m["releases"][0]["tag"]
            if not e.get("doi") and m.get("zenodo_dois_im_readme"):
                e["doi"] = m["zenodo_dois_im_readme"][0]
            e["beschreibung"] = e.get("beschreibung") or m.get("beschreibung") or ""
            e["contributors"] = m.get("contributors", [])
        fehlt = []
        for f in PFLICHT.get(e["kategorie"], DEFAULT_PFLICHT):
            if f == "doi_oder_url":
                if not (e.get("doi") or e.get("url")):
                    fehlt.append("DOI/URL")
            elif not e.get(f):
                fehlt.append(f)
        for f in ("doi", "version", "lizenz"):
            if e["kategorie"] == "Daten/Software" and not e.get(f):
                fehlt.append(f)
        e["fehlt"] = fehlt
        e["zitat"] = zitat(e)
    tpl = (ROOT / "py" / "neu_template.html").read_text(encoding="utf-8")
    html = (tpl.replace("/*DATA*/[]", json.dumps(eintraege, ensure_ascii=False, default=str))
               .replace("/*KATS*/[]", json.dumps(KATEGORIEN, ensure_ascii=False))
               .replace("/*CMDS*/[]", json.dumps(CMDS, ensure_ascii=False)))
    out = ROOT / "docs" / "neu.html"
    out.parent.mkdir(exist_ok=True)
    out.write_text(html, encoding="utf-8")
    print(f"{len(eintraege)} Einträge -> docs/neu.html")


if __name__ == "__main__":
    main()
