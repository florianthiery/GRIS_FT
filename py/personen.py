#!/usr/bin/env python3
"""Weitere Personen in die Gesamtansicht (docs/index.html) übernehmen - ohne Validierung, ohne neue Einträge.

    python py\\personen.py            # alle Personen aus data/personen.yaml (ohne Hauptperson)
    python py\\personen.py AllardMees # nur diese Person

Liest data/export/<Person>/Research_Information_System.xlsx (+ gris.bib, optional) -> data/personen/<Person>.json
und baut docs/index.html neu. Gleiche Einträge (Titel + Jahr) mehrerer Personen werden zusammengeführt.
"""
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_overview as bo
import validate as v


def importiere(pid):
    ordner = bo.ROOT / "data" / "export" / pid
    xl = next(iter(sorted(ordner.glob("*.xlsx")) + sorted(ordner.glob("*.csv"))), None)
    if not xl:
        print(f"  {pid}: keine .xlsx/.csv in data/export/{pid}/ - übersprungen")
        return False
    bib = ordner / "gris.bib"
    items, probleme, entries = v.lies_tabelle(xl, bib if bib.exists() else None)
    for i, e in enumerate(entries, 1):
        e["nr"] = i
    bo.PERSONEN_DIR.mkdir(exist_ok=True)
    (bo.PERSONEN_DIR / f"{pid}.json").write_text(json.dumps(entries, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"  {pid}: {len(entries)} Einträge aus {xl.name}" + (" + gris.bib" if bib.exists() else " (ohne gris.bib: keine bib-Prüfung)"))
    for p in probleme[1:]:
        print("   Hinweis:", p)
    return True


def main():
    try:
        sys.stdout.reconfigure(errors="replace")
    except Exception:
        pass
    haupt = bo.hauptperson()
    ids = sys.argv[1:] or [p["id"] for p in bo.lade_personen() if p["id"] != haupt]
    if haupt in ids:
        sys.exit(f"{haupt} ist die Hauptperson: python py\\validate.py --uebernehmen")
    ok = [importiere(i) for i in ids]
    if not any(ok):
        return
    entries = json.loads(bo.OUT_JSON.read_text(encoding="utf-8"))
    bo.OUT_HTML.write_text(bo.build_html(entries), encoding="utf-8")
    gesamt = json.loads(bo.OUT_HTML.read_text(encoding="utf-8").split("const DATA = ")[1].split(";\nconst MATRIX")[0])
    print(f"docs/index.html neu gebaut: {len(gesamt)} Einträge gesamt")


if __name__ == "__main__":
    main()
