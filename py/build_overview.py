#!/usr/bin/env python3
"""GRIS-Export (PDF-Text + BibTeX) -> data/gris_alle.json + docs/index.html (filterbare Übersicht).

Aufruf (Windows cmd, im Repo-Root):
    pdftotext Research_Information_System.pdf data\\_raw.txt && python py\\build_overview.py
"""
import json
import re
import html
from collections import Counter
from difflib import SequenceMatcher
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
RAW = ROOT / "data" / "_raw.txt"
BIB = ROOT / "data" / "gris_export.bib"
OUT_JSON = ROOT / "data" / "gris_alle.json"
OUT_HTML = ROOT / "docs" / "index.html"

TYPES = [
    "Arbeits- und Diskussionspapier", "Beitrag im Sammelwerk", "Beitrag nicht auf Konferenz",
    "Daten/Software", "Herausgeberschaft", "Konferenzbeitrag", "Posterpräsentation",
    "Sonstiges", "Veranstaltung", "Vorlesung", "Zeitschriftenaufsatz",
]


def join_lines(lines):
    out = ""
    for ln in lines:
        ln = ln.strip()
        if not ln:
            continue
        if out and (out.endswith("-") or out.endswith("/")):
            out += ln
        else:
            out += (" " if out else "") + ln
    return out


def parse_pdf(raw=None):
    lines = Path(raw or RAW).read_text(encoding="utf-8").splitlines()
    clean = []
    for ln in lines:
        s = ln.strip().replace("\f", "")
        if s in ("Research Information System", "Ressourcentyp", "Zitation", "Jahr Webanzeige Löschen"):
            continue
        clean.append(s)
    text = "\n".join(clean)
    # Typ-Bezeichnung durch Seitenumbruch/Spaltenlayout getrennt ("Beitrag nicht auf" ... später "Konferenz")
    text = re.sub(r"(?m)^Beitrag nicht auf\n(?!\s*Konferenz)", "Beitrag nicht auf Konferenz\n", text)
    text = re.sub(r"(?m)(?<!Beitrag nicht auf\n)^Konferenz\n", "", text)
    # Ressourcentyp-Beginn: Typ (evtl. mit Zeilenumbruch) am Zeilenanfang
    type_alt = "|".join(re.escape(t).replace(r"\ ", r"\s+") for t in sorted(TYPES, key=len, reverse=True))
    pat = re.compile(rf"(?m)^({type_alt})(?=[ \t]|\n)[ \t]*\n?")
    pos = [(m.start(), m.end(), re.sub(r"\s+", " ", m.group(1))) for m in pat.finditer(text)]
    pos = [p for p in pos if not text[p[1]:p[1] + 10].startswith("im Rahmen")]  # Falschtreffer im Zitat
    entries = []
    for i, (s, e, typ) in enumerate(pos):
        body = text[e:(pos[i + 1][0] if i + 1 < len(pos) else len(text))]
        ym = list(re.finditer(r"(?m)^(\d{4}) (\d{2})[ \t]*$", body))
        m = ym[-1] if ym else None
        if not m:  # Jahr/Webanzeige steht inline im Zitat (Spaltenlayout)
            ym = list(re.finditer(r"(?<!\d)((?:19|20)\d{2}) (0\d)(?!\d)", body))
            m = ym[-1] if ym else None
        cit = (body[:m.start()] + body[m.end():]) if m else body
        cit = join_lines(cit.splitlines())
        if not m:  # Fallback: Jahr aus dem Zitat
            ym2 = re.search(r"[\s.](?:19|20)\d{2}(?= \(Forthcoming\)|\.)", cit)
            fy = int(ym2.group(0).strip(". ")) if ym2 else None
        entries.append({"typ": typ, "zitation": cit,
                        "jahr": int(m.group(1)) if m else fy,
                        "webanzeige": m.group(2) if m else "",
                        "jahr_aus_zitat": not m})
    return entries


def parse_bib(path=None):
    items = []
    for blk in re.split(r"(?m)^@", Path(path or BIB).read_text(encoding="utf-8-sig"))[1:]:
        d = {}
        for k, v in re.findall(r"(?ms)^\s*(\w+)\s*=\s*\{(.*?)\},?\s*$", blk):
            d[k] = re.sub(r"\s+", " ", v).strip()
        if "title" in d:
            if d.get("subtitle"):
                d["title_full"] = d["title"] + ": " + d["subtitle"]
            else:
                d["title_full"] = d["title"]
            items.append(d)
    return items


def norm(s):
    return re.sub(r"[^a-z0-9]", "", s.lower())


def serie_key(e):
    """Schlüssel für 'gleiche Reihe in anderem Jahr': Veranstaltung/Zeitschrift ohne Jahreszahlen bzw. Titel ohne Versionen."""
    c = e["zitation"]
    m = re.search(r'["”]\s*(?:In\s+)?([^.,]+?)(?:[,.]|$)', c.split('"', 2)[-1] if c.count('"') >= 2 else "")
    if e["typ"] in ("Konferenzbeitrag", "Posterpräsentation", "Beitrag nicht auf Konferenz", "Veranstaltung") and c.count('"') >= 2:
        after = c.split('"')[-1].strip(" .")
        v = after.split(",")[0]
        v = re.sub(r"\d+", "", v)
        v = re.sub(r"(?i)\b(athen|wien|köln|bochum|münster|karlsruhe|würzburg|online|internet|aachen|rom|berlin|mainz|glasgow|oxford|limasol|ghent)\b", "", v)
        return norm(v)
    if e["typ"] == "Daten/Software":
        t = re.sub(r"\b(version|v)?\s*\.?\d+(\.\d+)*\b|\[.*?\]|\(.*?\)", "", c.split(". ", 2)[-1].split(" doi")[0].split(" http")[0], flags=re.I)
        return norm(t)[:40]
    if e["typ"] in ("Zeitschriftenaufsatz", "Beitrag im Sammelwerk", "Arbeits- und Diskussionspapier"):
        after = c.split('"')[-1].strip(" .") if c.count('"') >= 2 else ""
        v = re.sub(r"\d+", "", after.replace("In ", "", 1).split(",")[0].split(":")[0])
        return norm(v)[:40]
    return ""


def enrich(entries, bib):
    for e in entries:
        c = e["zitation"]
        # Flags
        flags = []
        if re.search(r"peer-?\s?reviewed", c):
            flags.append("peer-reviewed")
        if re.search(r"\binvited\b", c):
            flags.append("invited")
        if re.search(r"\binternational\b", c):
            flags.append("international")
        if "ISI/Web of Science" in c:
            flags.append("WoS")
        e["flags"] = flags
        m = re.search(r"Access:\s*([a-z ]+?)(?:\s+\d{4}|$|\.|\s{2})", c + " ")
        m2 = re.search(r"Access:\s*(gold|green|diamond|closed|type unclear|bronze|hybrid)", c)
        e["access"] = m2.group(1) if m2 else ""
        d = re.search(r"https?://\s?doi\.org/\s?(10\.[^\s]+?)\.?(?=\s|$)", c)
        e["doi"] = d.group(1).rstrip(".") if d else ""
        e["forthcoming"] = "Forthcoming" in c
        e["gris_jahr_abweichung"] = False
        # Bib-Abgleich: Titel
        best, bs = None, 0
        cn = norm(c)
        for b in bib:
            tn = norm(b["title_full"])
            if not tn:
                continue
            if tn in cn:
                sc = 1.0
            else:
                sc = SequenceMatcher(None, tn[:80], cn[:400]).quick_ratio() * 0.5
            if sc > bs and str(b.get("year")) == str(e["jahr"]):
                best, bs = b, sc
        e["bib_match"] = bool(best and bs >= 1.0)
        if best and bs >= 1.0:
            e["bib_titel"] = best["title_full"]
            # Ligatur-Schäden (fi/fl) aus dem PDF reparieren: Titel im Zitat ersetzen
            tn = norm(best["title_full"])
        else:
            e["bib_titel"] = ""
    for e in entries:
        e["serie"] = serie_key(e)
    return entries


def fix_ligatures(entries, bib):
    """PDF verliert die Ligaturen fi/fl/ff. Titel/Zitation anhand des BibTeX ersetzen, wo der Titel nicht passt."""
    lig = {"fi": "", "fl": "", "ff": "", "ffi": ""}
    for e in entries:
        c = e["zitation"]
        m = re.search(r'"(.+?)"', c)
        if not m:
            continue
        pdf_title = m.group(1)
        pn = norm(pdf_title)
        for b in bib:
            if str(b.get("year")) != str(e["jahr"]):
                continue
            bn = norm(b["title_full"])
            # gleiche Länge-Toleranz: BibTeX-Titel enthält mehr Zeichen (fi,fl) als PDF
            if abs(len(bn) - len(pn)) <= 6 and SequenceMatcher(None, bn, pn).ratio() > 0.93 and bn != pn:
                e["zitation"] = c.replace(pdf_title, b["title_full"].rstrip(".") + ".", 1) if False else c
                e["titel_korrigiert"] = b["title_full"]
                break
    return entries


RESSOURCENTYP_BAUM = {
    "Publikation": ["Monographie", "Herausgeberschaft", "Zeitschriftenaufsatz", "Beitrag im Sammelwerk",
                    "Arbeits- und Diskussionspapier", "Bibliographie", "Sonstiger Artikel", "Daten/Software"],
    "Vortrag": ["Konferenzbeitrag", "Beitrag nicht auf Konferenz"],
    "Organisation / Durchführung": ["Veranstaltung"],
    "Lehre": ["Vorlesung", "Seminar", "Übung", "Kolloquium", "Sonstiges"],
    "Sonstiges": ["Beiträge oder Interviews in nicht-wissenschaftlichen Medien", "Sonstiges", "Posterpräsentation"],
    "Gutachten": ["Gutachten"],
}
_TYP2G = {t: g for g, ts in RESSOURCENTYP_BAUM.items() for t in ts if t != "Sonstiges"}


def _autoren_aus_zitat(c):
    m = re.match(r"(.+?)\.\s+(?:19|20)\d{2}\b", c)
    if not m:
        return []
    s = re.sub(r",?\s+ed\.?$", "", m.group(1).strip())
    s = re.sub(r",?\s+and\s+", ", ", s)
    t = [x.strip() for x in s.split(", ") if x.strip()]
    if len(t) >= 2 and " " not in t[1]:
        t = [f"{t[1]} {t[0]}"] + t[2:]
    return t


def _quelle_roh(e):
    c = e["zitation"]
    if c.count('"') < 2:
        return ""
    after = c.split('"')[-1].strip(" .")
    if e["typ"] in ("Konferenzbeitrag", "Posterpräsentation", "Beitrag nicht auf Konferenz", "Veranstaltung"):
        v = after.split(",")[0]
    elif e["typ"] in ("Zeitschriftenaufsatz", "Beitrag im Sammelwerk", "Arbeits- und Diskussionspapier"):
        v = after.replace("In ", "", 1).split(",")[0].split(":")[0]
    else:
        return ""
    v = re.split(r"\.\s|\s(?:doi|Access|peer-reviewed|international|invited)\b", v)[0]
    v = re.sub(r"\b(?:19|20)\d{2}\b|\b\d+[-–]\d+\b|\b\d{1,2}\b", "", v)
    v = re.sub(r"\(\s*\)|\(\s*$", "", v)
    v = re.sub(r"\s+", " ", v).strip(" -–|.")
    return v[:80] if len(v) >= 3 and v.lower() != "doi" else ""


def ansicht(entries):
    import kategorien
    kategorien.fuer_eintraege(entries)
    """Zusatzfelder für die Hauptseite: gruppe, autoren, quelle (Label je Reihe)."""
    labels = {}
    for e in entries:
        e["gruppe"] = _TYP2G.get(e["typ"], "Sonstiges")
        e["autoren"] = _autoren_aus_zitat(e["zitation"])
        r = _quelle_roh(e)
        if e.get("serie") and r:
            labels.setdefault(e["serie"], Counter())[r] += 1
    for e in entries:
        c = labels.get(e.get("serie"))
        e["quelle"] = c.most_common(1)[0][0] if c else ""
    return entries


PERSONEN_YAML = ROOT / "data" / "personen.yaml"
PERSONEN_DIR = ROOT / "data" / "personen"


def lade_personen():
    import yaml
    if not PERSONEN_YAML.exists():
        return [{"id": "FlorianThiery", "kuerzel": "FT", "name": "Florian Thiery", "hauptperson": True}]
    return yaml.safe_load(PERSONEN_YAML.read_text(encoding="utf-8"))["personen"]


def hauptperson():
    return next((p["id"] for p in lade_personen() if p.get("hauptperson")), lade_personen()[0]["id"])


def _eintrag_key(e):
    m = re.search(r'"(.+?)"', e["zitation"])
    t = norm(m.group(1)) if m else norm(e["zitation"])[:100]
    return (t, e.get("jahr"), e.get("typ"))


def zusammenfuehren(entries):
    """Hauptperson-Einträge + Einträge der übrigen Personen (data/personen/<id>.json);
    gleicher Titel + Jahr + Typ = derselbe Eintrag (laut GRIS-Export identisch) -> ein Eintrag mit mehreren Personen.
    Innerhalb einer Person werden gleiche Schlüssel nicht verschmolzen (z. B. Vortrag + Poster mit gleichem Titel)."""
    haupt = hauptperson()
    index = {}
    for e in entries:
        e["personen"] = [haupt]
        index.setdefault(_eintrag_key(e), []).append(e)
    nr = max([e.get("nr", 0) for e in entries] + [0])
    for pr in lade_personen():
        f = PERSONEN_DIR / (pr["id"] + ".json")
        if pr["id"] == haupt or not f.exists():
            continue
        benutzt = set()
        for e in json.loads(f.read_text(encoding="utf-8")):
            k = _eintrag_key(e)
            frei = [x for x in index.get(k, []) if id(x) not in benutzt and pr["id"] not in x["personen"]]
            if frei:
                frei[0]["personen"].append(pr["id"])
                benutzt.add(id(frei[0]))
            else:
                nr += 1
                e["nr"], e["personen"] = nr, [pr["id"]]
                entries.append(e)
                index.setdefault(k, []).append(e)
                benutzt.add(id(e))
    return entries


def build_html(entries):
    entries = ansicht(zusammenfuehren(entries))
    personen = lade_personen()
    years = sorted({e["jahr"] for e in entries if e["jahr"]}, reverse=True)
    aut = Counter(a for e in entries for a in e["autoren"])
    quel = Counter(e["quelle"] for e in entries if e["quelle"])
    types = sorted({e["typ"] for e in entries})
    flags = ["peer-reviewed", "invited", "international", "WoS"]
    accesses = sorted({e["access"] for e in entries if e["access"]})
    data = json.dumps(entries, ensure_ascii=False)
    matrix = Counter((e["jahr"], e["typ"]) for e in entries)
    matrix_json = json.dumps({f"{y}|{t}": n for (y, t), n in matrix.items()}, ensure_ascii=False)
    tpl = (ROOT / "py" / "overview_template.html").read_text(encoding="utf-8")
    return (tpl.replace("/*DATA*/[]", data)
               .replace("/*MATRIX*/{}", matrix_json)
               .replace("/*YEARS*/[]", json.dumps(years))
               .replace("/*TYPES*/[]", json.dumps(types, ensure_ascii=False))
               .replace("/*ACCESS*/[]", json.dumps(accesses))
               .replace("/*PERSONEN*/[]", json.dumps(personen, ensure_ascii=False))
               .replace("/*TYPEN*/{}", json.dumps(RESSOURCENTYP_BAUM, ensure_ascii=False))
               .replace("/*AUTOREN*/[]", json.dumps(aut.most_common(), ensure_ascii=False))
               .replace("/*QUELLEN*/[]", json.dumps(quel.most_common(), ensure_ascii=False)))


def main():
    bib = parse_bib()
    entries = enrich(parse_pdf(), bib)
    entries = fix_ligatures(entries, bib)
    for i, e in enumerate(entries, 1):
        e["nr"] = i
    OUT_JSON.write_text(json.dumps(entries, ensure_ascii=False, indent=1), encoding="utf-8")
    OUT_HTML.parent.mkdir(exist_ok=True)
    OUT_HTML.write_text(build_html(entries), encoding="utf-8")
    c = Counter(e["typ"] for e in entries)
    print(f"{len(entries)} Einträge (BibTeX: {len(bib)})")
    for t, n in sorted(c.items()):
        print(f"  {n:4d}  {t}")
    print("ohne Jahr:", sum(1 for e in entries if not e["jahr"]))


if __name__ == "__main__":
    main()
