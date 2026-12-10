#!/usr/bin/env python3
"""data/neu_2026.yaml (+ optional data/repo_meta.json) -> docs/neu.html

Windows cmd, im Repo-Root (eine Zeile):
    python py\\build_neu.py
"""
import json
import re
import sys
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

# Ressourcentyp-Baum der GRIS-Maske (Screenshots 2026-12-10): Gruppe -> Typen
RESSOURCENTYP_BAUM = {
    "Gutachten": ["Gutachten"],
    "Lehre": ["Vorlesung", "Seminar", "Übung", "Kolloquium", "Sonstiges"],
    "Organisation / Durchführung": ["Veranstaltung"],
    "Publikation": ["Monographie", "Herausgeberschaft", "Zeitschriftenaufsatz", "Beitrag im Sammelwerk",
                    "Arbeits- und Diskussionspapier", "Bibliographie", "Sonstiger Artikel", "Daten/Software"],
    "Sonstiges": ["Beiträge oder Interviews in nicht-wissenschaftlichen Medien", "Sonstiges", "Posterpräsentation"],
    "Vortrag": ["Konferenzbeitrag", "Beitrag nicht auf Konferenz"],
}
GRUPPEN = ["Publikation", "Vortrag", "Organisation / Durchführung", "Lehre", "Sonstiges", "Gutachten"]
TYP2GRUPPE = {typ: g for g, typen in RESSOURCENTYP_BAUM.items() for typ in typen if typ != "Sonstiges"}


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
    if e.get("typ") == "Herausgeberschaft":   # Muster deRSE25: "Autor, ed. 2025. Titel. Reihe Band. Ort: Verlag. doi: ... Access: diamond"
        a = autoren_gris(e.get("herausgeber") or e.get("autoren", []))
        teile = [f"{a}, ed." if a else "", f"{e.get('jahr', '')}.", f"{e.get('titel', '')}."]
        if e.get("reihe"):
            teile.append(f"{e['reihe']} {e.get('band', '')}".strip() + ".")
        if e.get("verlag"):
            teile.append((f"{e['verlagsort']}: " if e.get("verlagsort") else "") + f"{e['verlag']}.")
        if e.get("doi"):
            teile.append(f"doi: https://doi.org/{e['doi']}.")
        if e.get("access"):
            teile.append(f"Access: {e['access']}")
        return " ".join(t for t in teile if t)
    parts = [autoren_gris(e.get("autoren", [])) + "." if e.get("autoren") else "",
             f"{e.get('jahr', '')}.", f"{e.get('titel', '')}."]
    if e.get("version"):
        parts[-1] = f"{e['titel']} ({e['version']})."
    if e.get("doi"):
        parts.append(f"doi: https://doi.org/{e['doi']}.")
    if e.get("url"):
        parts.append(e["url"])
    return " ".join(p for p in parts if p)


def _de_datum(v):
    v = str(v or "").strip()
    m = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", v)
    return f"{m.group(3)}.{m.group(2)}.{m.group(1)}" if m else v


ACCESS_MAP = {"gold": "Open: Gold", "green": "Open: Grün", "grün": "Open: Grün", "diamond": "Open: Diamant",
              "diamant": "Open: Diamant", "closed": "Closed"}


def gris_werte(e, maske_def):
    """Werte so, wie sie in die GRIS-Maske eingetragen werden (Schlüssel = Feldkatalog)."""
    flags = set(e.get("flags", []) or [])
    kat = maske_def["feldkatalog"]
    g = {k: "" for k in kat}

    def txt(v):
        return "; ".join(map(str, v)) if isinstance(v, list) else ("" if v is None else str(v))

    # direkte Übernahme gleichnamiger Felder
    for k in kat:
        if k in e:
            g[k] = txt(e[k])
    # Aliase / Ableitungen
    g["autoren"] = "; ".join(e.get("autoren", []))
    titel = e.get("titel", "")
    if e.get("kategorie") == "Daten/Software" and e.get("version"):
        titel = f"{titel} (Version {str(e['version']).lstrip('v')})"
    g["titel"] = titel
    g["jahr"] = txt(e.get("jahr", ""))
    g["hauptveranstaltung"] = txt(e.get("hauptveranstaltung") or e.get("veranstaltung"))
    g["veranstaltungsort"] = txt(e.get("veranstaltungsort") or e.get("ort"))
    datum = str(e.get("datum", "") or "")
    teile = [t.strip() for t in re.split(r"\s+bis\s+|\s+-\s+", datum)] if datum else []
    g["startdatum"] = _de_datum(e.get("startdatum") or (teile[0] if teile else ""))
    g["enddatum"] = _de_datum(e.get("enddatum") or (teile[1] if len(teile) > 1 else ""))
    g["embargo"] = _de_datum(e.get("embargo"))
    for k, flag in (("peer_review", "peer-reviewed"), ("eingeladen", "invited"), ("international", "international"),
                    ("keynote", "keynote")):
        g[k] = "ja" if (e.get(k) or flag in flags) else ""
    g["internationale_beteiligung"] = "ja" if (e.get("internationale_beteiligung") or "international" in flags) else ""
    g["erscheint"] = "ja" if (e.get("erscheint") or e.get("status_publikation") == "forthcoming") else ""
    acc = str(e.get("access", "") or "").lower()
    g["access"] = ACCESS_MAP.get(acc, e.get("access", "") or "")
    for k, f in kat.items():
        if not g.get(k) and f.get("default"):
            g[k] = f["default"]
    if e.get("kategorie") == "Daten/Software" and not e.get("notiz"):
        teile = []
        if e.get("lizenz"):
            teile.append(f"Lizenz: {e['lizenz']}.")
        if e.get("gehoert_zu"):
            teile.append(f"Teil von: {e['gehoert_zu']}.")
        g["notiz"] = " ".join(teile)
    g["abstract"] = e.get("beschreibung", "") or e.get("abstract", "") or ""
    g["doi"] = f"https://doi.org/{e['doi']}" if e.get("doi") else ""
    g["url"] = e.get("url", "") or ""
    g["kategorien"] = " | ".join(" › ".join(k) if isinstance(k, list) else str(k) for k in e.get("kategorien", []) or [])
    return g


sys.path.insert(0, str(Path(__file__).resolve().parent))
import kategorien as kat  # noqa: E402


def main():
    masken = yaml.safe_load((ROOT / "data" / "masken.yaml").read_text(encoding="utf-8"))
    neu_yaml = yaml.safe_load((ROOT / "data" / "neu_2026.yaml").read_text(encoding="utf-8"))
    eintraege = neu_yaml["eintraege"] or []
    korrekturen = neu_yaml.get("korrekturen") or []
    meta_p = ROOT / "data" / "repo_meta.json"
    meta = json.loads(meta_p.read_text(encoding="utf-8")) if meta_p.exists() else {}
    er_p = ROOT / "data" / "erfasst.json"
    erfasst = json.loads(er_p.read_text(encoding="utf-8")) if er_p.exists() else {}
    for e in eintraege:
        m = meta.get(e["id"], {})
        e["gruppe"] = TYP2GRUPPE.get(e["typ"], "Sonstiges")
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
        e["gris"] = gris_werte(e, masken)
        mk = masken["masken"].get(e["typ"]) or masken["masken"].get(e["kategorie"]) or masken["masken"]["Daten/Software"]
        e["maske_felder"] = mk["felder"] + mk["tabs"] + mk["rechts"]
        e["maske_unvollstaendig"] = mk.get("vollstaendig") is False
        fehlt = [masken["feldkatalog"][f]["label"] for f in e["maske_felder"]
                 if masken["feldkatalog"][f].get("pflicht") and not e["gris"].get(f)]
        if e["kategorie"] == "Daten/Software" and not (e["gris"]["doi"] or e["gris"]["url"]):
            fehlt.append("DOI/URL")
        if not e["gris"]["kategorien"]:
            fehlt.append("Kategorien")
        er = erfasst.get(e["id"])
        e["erfasst"] = er["status"] if er else ""
        if er and er["status"] == "ok":
            fehlt = []   # laut Validator in GRIS angekommen
        elif er:
            fehlt = ["in GRIS prüfen: " + x for x in er.get("offen", [])] or ["in GRIS prüfen"]
        e["fehlt"] = fehlt
        e["zitat"] = zitat(e)
        e["kat_kurz"], e["kat_pfad"] = kat.kurz(e), kat.pfad(e)
    tpl = (ROOT / "py" / "neu_template.html").read_text(encoding="utf-8")
    html = (tpl.replace("/*KORR*/[]", json.dumps(korrekturen, ensure_ascii=False))
               .replace("/*DATA*/[]", json.dumps(eintraege, ensure_ascii=False, default=str))
               .replace("/*KATS*/[]", json.dumps(GRUPPEN, ensure_ascii=False))
               .replace("/*TYPEN*/{}", json.dumps({g.replace("/", "/"): v for g, v in RESSOURCENTYP_BAUM.items()}, ensure_ascii=False))
               .replace("/*MASKEN*/{}", json.dumps({"felder": masken["feldkatalog"], "masken": masken["masken"],
                                                    "baum": masken["kategorien_baum"],
                                                    "beispiele": masken["beispiele_angehakt"]}, ensure_ascii=False)))
    out = ROOT / "docs" / "neu.html"
    out.parent.mkdir(exist_ok=True)
    out.write_text(html, encoding="utf-8")
    print(f"{len(eintraege)} Einträge -> docs/neu.html")


if __name__ == "__main__":
    main()
