"""Kategorie-Zuordnung (GRIS 'Kategorien'-Baum) aus data/neu_2026.yaml.

Der GRIS-Export enthält keine Kategorien. Bekannt ist die Zuordnung daher nur für die Einträge der
Nachtragsliste; für alle anderen bleibt das Feld leer.
"""
import re
import unicodedata
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parent.parent


def _n(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]+", "", s)


def kurz(e):
    """Blattnamen der Kategorien, z. B. 'NFDI4Objects' (mehrere mit ' | ')."""
    return " | ".join((k[-1] if isinstance(k, list) else str(k)) for k in e.get("kategorien") or [])


def pfad(e):
    return " | ".join(" › ".join(k) if isinstance(k, list) else str(k) for k in e.get("kategorien") or [])


def lade_soll():
    p = ROOT / "data" / "neu_2026.yaml"
    return (yaml.safe_load(p.read_text(encoding="utf-8")) or {}).get("eintraege") or []


def fuer_eintraege(entries):
    """Setzt e['kategorie'] / e['kategorie_pfad'] für Übersichts-Einträge, die zu einem Soll-Eintrag passen
    (gleiches Jahr + gleicher Typ + Titel im Zitat enthalten)."""
    soll = [(s, _n(s.get("titel"))) for s in lade_soll() if s.get("kategorien")]
    for e in entries:
        e["kategorie"], e["kategorie_pfad"] = "", ""
        if e.get("jahr") != 2026:
            continue
        z = _n(e.get("zitation"))
        for s, t in soll:
            if t and s.get("jahr") == e["jahr"] and s.get("typ") == e["typ"] and t in z:
                e["kategorie"], e["kategorie_pfad"] = kurz(s), pfad(s)
                break
    return entries
