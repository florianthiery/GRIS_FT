"""Dreiwege-Abgleich: Original (DOI-Metadaten) <-> Soll (neu_2026.yaml) <-> GRIS (Export).

GRIS ist am Ende die Wahrheit - aber nur, was du ausdrücklich bestätigst. Jede Abweichung wird einzeln
entschieden und in data/abgleich.yaml festgehalten:

  gris      GRIS stimmt  -> Soll (YAML) wird angepasst        (Status: "entschieden", bis das YAML passt)
            Bei Abweichungen vom Original (DOI-Metadaten) heißt das: bewusst akzeptiert, kein weiterer Schritt
  original  Original/Soll stimmt -> GRIS muss geändert werden (Status: "entschieden", bis der Export passt)

Eine Entscheidung gilt nur, solange der GRIS-Wert unverändert ist. Ändert sich der Export danach noch einmal
anders, wird die Abweichung wieder offen (Schleife). Passt Soll und GRIS, verschwindet sie von selbst.

Aufruf (Windows cmd, eine Zeile):
  python py\\abgleich.py            Schleife über alle offenen Abweichungen
  python py\\abgleich.py --liste    nur anzeigen, nichts ändern
"""
import argparse
import datetime
import json
import re
import sys
import unicodedata
import urllib.request
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
ABGLEICH = DATA / "abgleich.yaml"
CACHE = DATA / "original_cache.json"
NEU = DATA / "neu_2026.yaml"
HEUTE = datetime.date.today().isoformat()


def _n(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]+", "", s)


# --------------------------------------------------------------------------- Entscheidungen
def lade():
    if not ABGLEICH.exists():
        return {}
    d = yaml.safe_load(ABGLEICH.read_text(encoding="utf-8")) or {}
    return {f"{e['id']}|{e['feld']}": e for e in d.get("entscheidungen") or []}


def speichere(dec):
    liste = sorted(dec.values(), key=lambda e: (e["id"], e["feld"]))
    kopf = "# Entscheidungen aus py/abgleich.py. gilt: gris = GRIS stimmt (YAML anpassen), original = Original/Soll stimmt (GRIS ändern).\n"
    ABGLEICH.write_text(kopf + yaml.safe_dump({"entscheidungen": liste}, allow_unicode=True, sort_keys=False), encoding="utf-8")


def gilt(dec, sid, check):
    """Gültige Entscheidung zu einer Abweichung oder None (ungültig, sobald sich der GRIS-Wert geändert hat)."""
    d = dec.get(f"{sid}|{check['feld']}")
    if d and str(d.get("ist")) == str(check["ist"]):
        return d["gilt"]
    return None


# --------------------------------------------------------------------------- Original (DOI-Metadaten)
def _cache():
    return json.loads(CACHE.read_text(encoding="utf-8")) if CACHE.exists() else {}


def _familie(a):
    """Nachname aus CSL-Autor (family, sonst 'Nachname, Vorname' aus literal)."""
    return (a.get("family") or (a.get("literal") or "").split(",")[0]).strip()


def hole(doi, offline_meldung=[False]):
    """CSL-JSON zur DOI (doi.org, Content Negotiation: Crossref, DataCite, Zenodo ...). None, wenn nicht erreichbar."""
    doi = re.sub(r"^https?://(dx\.)?doi\.org/", "", doi.strip())
    c = _cache()
    if doi in c:
        o = c[doi]
        o["autoren"] = [x.split(",")[0].strip() for x in o.get("autoren", [])]   # Cache aus älteren Läufen: 'Nachname, Vorname'
        return o
    if offline_meldung[0]:   # in diesem Lauf schon gescheitert -> nicht erneut versuchen
        return None
    try:
        rq = urllib.request.Request("https://doi.org/" + doi, headers={"Accept": "application/vnd.citationstyles.csl+json",
                                                                        "User-Agent": "GRIS_FT/1.0 (mailto:florian.thiery@leiza.de)"})
        j = json.loads(urllib.request.urlopen(rq, timeout=15).read().decode("utf-8"))
    except Exception as ex:
        if not offline_meldung[0]:
            print(f"  ! Original-Abgleich: doi.org nicht erreichbar ({str(ex)[:70]}) – Einträge ohne Cache werden übersprungen.")
            offline_meldung[0] = True
        return None
    t = j.get("title") or ""
    jahr = ((j.get("issued") or j.get("published") or {}).get("date-parts") or [[None]])[0][0]
    o = {"titel": t if isinstance(t, str) else " ".join(t), "autoren": [_familie(a) for a in j.get("author") or []],
         "jahr": jahr, "container": j.get("container-title") or "", "volume": j.get("volume") or "", "issue": j.get("issue") or "",
         "seiten": j.get("page") or ""}
    c[doi] = o
    CACHE.write_text(json.dumps(c, ensure_ascii=False, indent=1), encoding="utf-8")
    return o


def original_checks(s, it, nachname):
    """Original (DOI-Metadaten) gegen GRIS. Rückgabe wie pruefe(): Liste {feld, soll, ist, ok, stufe}."""
    doi = (s.get("doi") or "").strip()
    if not doi or it is None or s.get("typ") == "Herausgeberschaft":   # Band-/Heft-DOI: Metadaten beschreiben das Heft, nicht den Eintrag
        return []
    o = hole(doi)
    if not o:
        return []
    ch = []
    tx = _n(it["text"])
    if o["titel"]:
        ok = _n(o["titel"]) in tx
        ch.append({"feld": "Titel (Original)", "soll": o["titel"], "ist": it["titel"] or it["text"][:90], "ok": ok, "stufe": "fehler"})
    if o["autoren"]:
        pos, ab, miss = [], 0, []
        for a in o["autoren"]:
            i = tx.find(_n(a), ab)
            if i >= 0:
                ab = i + 1
            else:
                miss.append(a)
        ch.append({"feld": "Autor*innen (Original)", "soll": ", ".join(o["autoren"]),
                   "ist": "alle in Zitation, Reihenfolge passt" if not miss else "fehlen/Reihenfolge: " + ", ".join(miss), "ok": not miss, "stufe": "fehler"})
    if o["jahr"] and it["jahr"]:
        ch.append({"feld": "Jahr (Original)", "soll": o["jahr"], "ist": it["jahr"], "ok": int(o["jahr"]) == int(it["jahr"]), "stufe": "fehler"})
    return ch


# --------------------------------------------------------------------------- YAML übernehmen
def yaml_setzen(sid, key, wert):
    """Ersetzt/ergänzt `key:` im Block des Eintrags `sid` in neu_2026.yaml (Kommentare der Zeile entfallen)."""
    zeilen = NEU.read_text(encoding="utf-8").split("\n")
    start = next((i for i, z in enumerate(zeilen) if re.match(rf"\s*- id: {re.escape(sid)}\s*$", z)), None)
    if start is None:
        return False
    ende = next((i for i in range(start + 1, len(zeilen)) if re.match(r"\s*- id: ", zeilen[i])), len(zeilen))
    if isinstance(wert, list):
        txt = "[" + ", ".join(wert) + "]"
    elif isinstance(wert, int):
        txt = str(wert)
    else:
        txt = json.dumps(wert, ensure_ascii=False) if re.search(r"[:#\"'\[\]{}]|^\s|\s$", str(wert)) else str(wert)
    neu = f"    {key}: {txt}"
    for i in range(start + 1, ende):
        if re.match(rf"    {re.escape(key)}:", zeilen[i]):
            zeilen[i] = neu
            break
    else:
        zeilen.insert(start + 2, neu)
    NEU.write_text("\n".join(zeilen), encoding="utf-8")
    return True


def als_yaml(feld, ist):
    """GRIS-Wert -> (yaml-key, wert) für die automatisch übernehmbaren Felder, sonst None."""
    ist = str(ist).strip()
    if ist in ("", "–", "fehlt in GRIS", "nicht im Zitat gefunden"):
        return None
    if feld in ("Access",):
        return "access", ist.lower()
    if feld in ("Jahr", "Jahr (Original)") and ist.isdigit():
        return "jahr", int(ist)
    if feld == "Typ":
        return "typ", ist
    if feld == "DOI":
        return "doi", re.sub(r"^https?://(dx\.)?doi\.org/", "", ist)
    if feld == "Flags":
        return "flags", [f.strip() for f in ist.split(",") if f.strip()]
    return None


# --------------------------------------------------------------------------- Schleife
def offene(rep, dec):
    for s in rep["soll"]:
        if s["status"] not in ("pruefen",):
            continue
        for c in s["checks"]:
            if not c["ok"] and c["stufe"] == "fehler" and not gilt(dec, s["id"], c):
                yield s, c


def main():
    try:
        sys.stdout.reconfigure(errors="replace")
    except Exception:
        pass
    ap = argparse.ArgumentParser(description="Abweichungen Soll/Original/GRIS einzeln entscheiden")
    ap.add_argument("--liste", action="store_true", help="nur anzeigen")
    a = ap.parse_args()
    p = DATA / "validierung.json"
    if not p.exists():
        sys.exit("data/validierung.json fehlt – erst python py\\validate.py ausführen.")
    rep = json.loads(p.read_text(encoding="utf-8"))
    dec = lade()
    offen = list(offene(rep, dec))
    # erledigte Entscheidungen aufräumen: Abweichung existiert nicht mehr
    aktiv = {f"{s['id']}|{c['feld']}" for s in rep["soll"] for c in s["checks"] if not c["ok"] or c.get("akzeptiert")}
    erledigt = [k for k in dec if k not in aktiv and any(s["id"] == k.split("|")[0] and s["status"] != "fehlt" for s in rep["soll"])]
    for k in erledigt:
        print(f"  erledigt: {k.replace('|', ' – ')}")
        dec.pop(k)
    umzusetzen = sum(1 for k, d in dec.items() if k in aktiv and d.get("umgesetzt") != "akzeptiert")
    akzeptiert = sum(1 for k, d in dec.items() if k in aktiv and d.get("umgesetzt") == "akzeptiert")
    print(f"{len(offen)} offene Abweichung(en); entschieden: {umzusetzen} noch umzusetzen, {akzeptiert} bewusst akzeptiert.")
    if a.liste or not offen:
        if erledigt and not a.liste:
            speichere(dec)
        return
    print("Für jede Abweichung: [g] GRIS stimmt (YAML anpassen)  [o] Original/Soll stimmt (in GRIS ändern)  [s] später  [q] Ende\n")
    geaendert = bool(erledigt)
    for i, (s, c) in enumerate(offen, 1):
        print(f"[{i}/{len(offen)}] {s['titel'][:90]}\n      {s['id']} · {c['feld']}\n      Original/Soll: {c['soll']}\n      GRIS:          {c['ist']}")
        while True:
            antw = input("      Entscheidung (g/o/s/q): ").strip().lower()
            if antw in ("g", "o", "s", "q"):
                break
        if antw == "q":
            break
        if antw == "s":
            continue
        d = {"id": s["id"], "feld": c["feld"], "gilt": "gris" if antw == "g" else "original", "ist": c["ist"], "soll": c["soll"], "datum": HEUTE}
        if antw == "g" and c["feld"].endswith("(Original)"):
            print("      -> GRIS gilt, Abweichung vom Original ist bewusst akzeptiert (gilt, solange der GRIS-Wert so bleibt).")
            d["umgesetzt"] = "akzeptiert"
        elif antw == "g":
            y = als_yaml(c["feld"], c["ist"])
            if y and yaml_setzen(s["id"], *y):
                print(f"      -> neu_2026.yaml: {y[0]} = {y[1]}")
                d["umgesetzt"] = "yaml"
            else:
                print("      -> Feld lässt sich nicht automatisch übernehmen; bitte im YAML von Hand anpassen (oder Claude melden).")
        else:
            print("      -> Bitte in GRIS korrigieren und neu exportieren.")
        dec[f"{s['id']}|{c['feld']}"] = d
        geaendert = True
    if geaendert:
        speichere(dec)
        print("\ndata/abgleich.yaml gespeichert. Danach: python py\\validate.py")


if __name__ == "__main__":
    main()
