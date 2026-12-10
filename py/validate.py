#!/usr/bin/env python3
"""Validator: neuer GRIS-Export (BibTeX / PDF / Excel / CSV) gegen Bestand und Nachtragsliste.

Prüft
  1. Was ist seit dem letzten Stand NEU / ENTFERNT / GEÄNDERT?
  2. Welche Einträge aus data/neu_2026.yaml sind angekommen (Jahr, Typ, DOI, Autor*innen,
     Access, Flags, Veranstaltung stimmen?) und welche FEHLEN noch?
  3. Ist der Bestand 2026 (data/gris_2026_stand.yaml) noch vollständig?
  4. Interne Konsistenz (BibTeX vs. PDF, doppelte Cite-Keys, Einträge ohne Jahr/DOI ...)

Aufruf (Windows cmd, im Repo-Root), Dateien in beliebiger Kombination:
    python py\\validate.py                      (nimmt data\\export\\gris.bib + Research_Information_System.xlsx)
    python py\\validate.py gris.txt Research_Information_System.pdf
    python py\\validate.py export.xlsx
Mit --uebernehmen wird der Export zum neuen Bestand (gris_export.bib, gris_alle.json, index.html),
data/erfasst.json fortgeschrieben und docs/neu.html neu gebaut.

Ergebnis: Konsole + docs/validierung.html + data/validierung.json
"""
import argparse
import csv
import datetime
import html
import json
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
from collections import Counter, defaultdict
from difflib import SequenceMatcher
from pathlib import Path

import yaml

sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_overview as bo  # noqa: E402
import kategorien as kat  # noqa: E402
import abgleich as ab  # noqa: E402

ROOT = bo.ROOT
DATA = ROOT / "data"
HEUTE = datetime.date.today().isoformat()
TEIL_EXPORT_ANTEIL = 0.8   # unter 80 % des Bestands gilt ein Upload als Teilexport


# --------------------------------------------------------------------------- Helfer
def n2(s):
    """Normalisierung für Vergleiche: ohne Akzente/Satzzeichen, Ligaturen fi/fl/ff entfernt (PDF verliert sie)."""
    s = unicodedata.normalize("NFKD", s or "").lower()
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = re.sub(r"[^a-z0-9]", "", s)
    for lig in ("ffi", "ff", "fi", "fl"):
        s = s.replace(lig, "")
    return s


def clean_doi(d):
    d = (d or "").strip().lower()
    return re.sub(r"^(https?://)?(dx\.)?doi\.org/", "", d).rstrip(". ")


def zitat_titel(z):
    m = re.search(r'["“](.+?)["”]', z or "")
    return m.group(1).strip(" .") if m else ""


def nachname(a):
    a = a.strip()
    if "," in a:
        return a.split(",")[0].strip()
    return a.split()[-1] if a.split() else a


def item_aus_entry(e, quelle):
    return {"quelle": quelle, "titel": e.get("titel_x") or zitat_titel(e["zitation"]), "text": e["zitation"],
            "jahr": e.get("jahr"), "typ": e.get("typ", ""), "doi": clean_doi(e.get("doi", "")),
            "autoren": None, "flags": set(e.get("flags") or []), "access": e.get("access") or "",
            "webanzeige": e.get("webanzeige", ""), "entry": e}


# --------------------------------------------------------------------------- Einlesen
def lies_bib(path):
    txt = Path(path).read_text(encoding="utf-8-sig")
    n_at = len(re.findall(r"(?m)^@\w+\s*\{", txt))
    keys = re.findall(r"(?m)^@\w+\s*\{\s*([^,\s]+)\s*,", txt)
    bib = bo.parse_bib(path)
    items, probleme = [], []
    for b in bib:
        jahr = int(b["year"]) if str(b.get("year", "")).isdigit() else None
        if jahr is None:
            probleme.append(f"BibTeX-Eintrag ohne gültiges Jahr: {b['title_full'][:70]}")
        items.append({"quelle": "bib", "titel": b["title_full"], "text": b["title_full"], "jahr": jahr, "typ": "",
                      "doi": clean_doi(b.get("doi", "")), "autoren": [a.strip() for a in b.get("author", "").split(" and ") if a.strip()],
                      "flags": None, "access": None, "webanzeige": "", "entry": b})
    if n_at != len(bib):
        probleme.append(f"{n_at} @-Einträge, aber nur {len(bib)} mit Titel gelesen")
    dup = [k for k, n in Counter(keys).items() if n > 1]
    if dup:
        probleme.append(f"Doppelte Cite-Keys (von GRIS vergeben, für Import ggf. relevant): {', '.join(dup[:8])}"
                        + (" …" if len(dup) > 8 else ""))
    return items, probleme


def pdf_zu_text(path):
    tmp = Path(tempfile.mkdtemp()) / "raw.txt"
    try:
        subprocess.run(["pdftotext", str(path), str(tmp)], check=True)
    except FileNotFoundError:
        sys.exit("pdftotext nicht gefunden. Entweder installieren (Poppler) oder vorher selbst ausführen:\n"
                 "  pdftotext Research_Information_System.pdf data\\_raw.txt\n"
                 "und dann die erzeugte data\\_raw.txt an validate.py übergeben.")
    return tmp


def lies_pdf_text(rawpath):
    entries = bo.enrich(bo.parse_pdf(rawpath), [])
    probleme = []
    for e in entries:
        if not e["jahr"]:
            probleme.append(f"PDF-Eintrag ohne Jahr: {e['zitation'][:70]}")
        elif e.get("jahr_aus_zitat"):
            probleme.append(f"Jahr nur aus dem Zitat abgeleitet: {e['zitation'][:70]}")
    return [item_aus_entry(e, "pdf") for e in entries], probleme, entries


KOPF = {
    "zitation": ("zitation", "citation", "literaturangabe", "bibliographischeangabe"),
    "titel": ("titel", "title"),
    "typ": ("ressourcentyp", "typ", "type", "resourcetype"),
    "jahr": ("jahr", "year"),
    "doi": ("doi",),
    "autoren": ("autor", "author", "autoren", "authors"),
    "webanzeige": ("webanzeige",),
    "access": ("access", "openaccess"),
}


def lies_tabelle(path, bib_path=None):
    p = Path(path)
    if p.suffix.lower() in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        blaetter = [[list(r) for r in ws.iter_rows(values_only=True)] for ws in wb.worksheets]
    else:
        raw = p.read_text(encoding="utf-8-sig")
        dia = csv.Sniffer().sniff(raw[:4000], delimiters=",;\t")
        blaetter = [list(csv.reader(raw.splitlines(), dia))]
    for rows in blaetter:
        for hi, row in enumerate(rows[:15]):
            kopf = {}
            for ci, c in enumerate(row):
                k = re.sub(r"[^a-zäöü]", "", str(c or "").lower())
                for name, alts in KOPF.items():
                    if k in alts and name not in kopf:
                        kopf[name] = ci
            if ("zitation" in kopf or "titel" in kopf) and len(kopf) >= 2:
                return _tabelle_zu_items(rows[hi + 1:], kopf, str(p.name), bib_path)
    sys.exit(f"{p.name}: keine Kopfzeile mit Spalten wie Ressourcentyp/Zitation/Titel/Jahr/DOI gefunden. "
             "Bitte Spaltennamen prüfen oder die ersten Zeilen schicken.")


def _tabelle_zu_items(rows, kopf, name, bib_path=None):
    def g(row, k):
        i = kopf.get(k)
        v = row[i] if i is not None and i < len(row) else None
        return "" if v is None else str(v).strip()

    entries, probleme = [], [f"Spaltenzuordnung {name}: " + ", ".join(sorted(kopf))]
    for row in rows:
        if not any(str(c or "").strip() for c in row):
            continue
        titel, zit = g(row, "titel"), g(row, "zitation")
        jahr_s = re.search(r"(?:19|20)\d{2}", g(row, "jahr"))
        jahr = int(jahr_s.group(0)) if jahr_s else None
        if not zit:
            zit = f'{g(row, "autoren")}. {jahr or ""}. "{titel}." {g(row, "doi")}'
        if jahr is None:
            m = re.search(r"[\s.]((?:19|20)\d{2})(?= \(Forthcoming\)|\.)", zit)
            jahr = int(m.group(1)) if m else None
        e = {"typ": g(row, "typ"), "zitation": zit, "jahr": jahr, "webanzeige": g(row, "webanzeige"),
             "jahr_aus_zitat": False, "titel_x": titel}
        if g(row, "doi"):
            e["doi_x"] = g(row, "doi")
        entries.append(e)
    entries = bo.enrich(entries, bo.parse_bib(bib_path))
    for e in entries:
        if e.get("doi_x") and not e["doi"]:
            e["doi"] = clean_doi(e["doi_x"])
        if not e["jahr"]:
            probleme.append(f"Zeile ohne Jahr: {e['zitation'][:70]}")
    return [item_aus_entry(e, "xlsx") for e in entries], probleme, entries


def erkenne_und_lies(pfad):
    p = Path(pfad)
    if not p.exists():
        sys.exit(f"Datei nicht gefunden: {p}")
    suf = p.suffix.lower()
    if suf == ".pdf":
        raw = pdf_zu_text(p)
        items, pr, entries = lies_pdf_text(raw)
        return {"art": "pdf", "datei": p.name, "items": items, "probleme": pr, "entries": entries, "raw": raw}
    if suf in (".xlsx", ".xlsm", ".csv"):
        items, pr, entries = lies_tabelle(p)
        return {"art": "xlsx", "datei": p.name, "items": items, "probleme": pr, "entries": entries}
    kopf = p.read_text(encoding="utf-8-sig", errors="replace")[:3000]
    if re.search(r"(?m)^@\w+\s*\{", kopf):
        items, pr = lies_bib(p)
        return {"art": "bib", "datei": p.name, "items": items, "probleme": pr, "path": p}
    if "Ressourcentyp" in kopf or "Research Information System" in kopf:
        items, pr, entries = lies_pdf_text(p)
        return {"art": "pdf", "datei": p.name, "items": items, "probleme": pr, "entries": entries, "raw": p}
    sys.exit(f"{p.name}: Format nicht erkannt (erwartet .bib/.txt mit BibTeX, .pdf, pdftotext-Textdatei, .xlsx oder .csv)")


def baseline_items(art):
    if art == "bib":
        items, _ = lies_bib(bo.BIB)
        return items
    alt = json.loads(bo.OUT_JSON.read_text(encoding="utf-8"))
    return [item_aus_entry(e, "pdf") for e in alt]


# --------------------------------------------------------------------------- Vergleich Neu <-> Alt
def key(it):
    return n2(it["titel"]) if it["titel"] else n2(it["text"])[:100]


def vergleiche(neu, alt):
    A = defaultdict(list)
    for a in alt:
        A[key(a)].append(a)
    gleich, nur_neu, rest = [], [], []

    def ident(n, a):   # vollständig gleicher Eintrag
        return n2(n["text"]) == n2(a["text"]) and n["jahr"] == a["jahr"] and n["typ"] == a["typ"] and n["doi"] == a["doi"]

    def aehnlich(n, a):   # gleiches Jahr und gleicher Typ (soweit bekannt)
        return n["jahr"] == a["jahr"] and (n["typ"] is None or a["typ"] is None or n["typ"] == a["typ"])
    # Titelgleiche Einträge (z. B. Vortrag + Poster, Talk + Proceedings) nicht nach Zeilenreihenfolge paaren:
    # erst identisch, dann gleiches Jahr/Typ, dann Rest der Reihe nach
    for stufe in (ident, aehnlich, lambda n, a: True):
        offen = []
        for n in (rest if stufe is not ident else neu):
            l = A.get(key(n))
            hit = next((a for a in l if stufe(n, a)), None) if l else None
            if hit:
                l.remove(hit)
                gleich.append((n, hit))
            else:
                offen.append(n)
        rest = offen
    nur_neu = [n for n in rest if not A.get(key(n))] + [n for n in rest if A.get(key(n))]
    entfernt = [a for l in A.values() for a in l]
    geaendert = []
    for n in list(nur_neu):
        tn = n2(n["text"])[:300]
        best, br = None, 0
        for a in entfernt:
            ta = n2(a["text"])[:300]
            sm = SequenceMatcher(None, tn, ta)
            if sm.real_quick_ratio() < 0.85 or sm.quick_ratio() < 0.85:
                continue
            r = sm.ratio()
            if r > br:
                best, br = a, r
        if best and br >= 0.85:
            geaendert.append({"neu": n, "alt": best, "was": ["Titel/Zitat angepasst"]})
            nur_neu.remove(n)
            entfernt.remove(best)
    for n, a in gleich:
        was = []
        for f, label in (("jahr", "Jahr"), ("typ", "Typ"), ("doi", "DOI"), ("access", "Access"), ("webanzeige", "Webanzeige")):
            if n[f] not in (None, "") or a[f] not in (None, ""):
                if n[f] is not None and a[f] is not None and n[f] != a[f]:
                    was.append(f"{label}: {a[f] or '–'} → {n[f] or '–'}")
        if n["flags"] is not None and a["flags"] is not None and n["flags"] != a["flags"]:
            was.append(f"Flags: {', '.join(sorted(a['flags'])) or '–'} → {', '.join(sorted(n['flags'])) or '–'}")
        if n["quelle"] != "bib" and n2(n["text"]) != n2(a["text"]):
            was.append("Zitat geändert")
        if n["autoren"] and a["autoren"] and n["autoren"] != a["autoren"]:
            was.append("Autor*innen geändert")
        if was:
            geaendert.append({"neu": n, "alt": a, "was": was})
    return nur_neu, entfernt, geaendert, len(gleich)


# --------------------------------------------------------------------------- Soll-Abgleich
def soll_titel(s):
    t = s.get("titel", "")
    if s.get("typ") == "Vorlesung":   # GRIS-Zitat der Vorlesung enthält den Untertitel nicht
        return t
    return t + (": " + s["untertitel"] if s.get("untertitel") else "")


_TYP_BESTAND = None


def typ_im_bestand(titel):
    """Ressourcentyp eines Titels laut zuletzt übernommenem Bestand (für bib-Einträge, die keinen Typ tragen)."""
    global _TYP_BESTAND
    if _TYP_BESTAND is None:
        _TYP_BESTAND = {}
        try:
            for e in json.loads(bo.OUT_JSON.read_text(encoding="utf-8")):
                _TYP_BESTAND.setdefault(n2(zitat_titel(e["zitation"])), set()).add(e["typ"])
        except Exception:
            pass
    t = _TYP_BESTAND.get(n2(titel), set())
    return next(iter(t)) if len(t) == 1 else ""


def kandidaten(s, items):
    """Alle plausiblen Treffer eines Soll-Eintrags: Liste (Score, Index, Art)."""
    doi = clean_doi(s.get("doi", ""))
    tn, kopf = n2(soll_titel(s)), n2(s.get("titel", "").split(":")[0])
    jahr = s.get("jahr")
    # Typ je Titel aus allen Quellen dieses Laufs (xlsx/pdf tragen Typen, bib nicht) + zuletzt übernommener Bestand
    typ_je_titel = {n2(x["titel"]): x["typ"] for x in items if x["typ"] and x["titel"]}
    out = []
    for i, it in enumerate(items):
        tx = n2(it["text"])
        ti = n2(it["titel"])
        ok_jahr = it["jahr"] in (None, jahr)
        it_typ = it["typ"] or typ_je_titel.get(ti) or typ_im_bestand(it["titel"])
        typ_passt = not (s.get("typ") and it_typ and it_typ != s["typ"])
        sc, h = 0, ""
        if doi and (doi == it["doi"] or doi in it["text"].lower()):
            sc, h = 1.0, "DOI"
        elif tn and tn in tx:
            # gleicher Titel, aber anderes Jahr UND anderer Ressourcentyp (ohne DOI-Treffer): anderer Beitrag
            # (z. B. Vortrag 2025 vs. Tagungsband-Beitrag 2026, oder Poster einer anderen Veranstaltung) -> kein Treffer
            if not ok_jahr and not typ_passt:
                continue
            sc, h = 0.98, "Titel"
        elif ok_jahr and typ_passt and len(kopf) >= 8 and (ti.startswith(kopf) if ti else kopf in tx):
            sc, h = 0.9, "Titelkopf"
        elif ok_jahr and typ_passt and tn and len(tn) >= 12 and (not ti or len(ti) <= 1.6 * len(tn)):
            sm = SequenceMatcher(None, tx, tn, autojunk=False)
            cover = sum(b.size for b in sm.get_matching_blocks() if b.size >= 4) / len(tn)
            if cover >= 0.85:
                sc, h = cover * 0.9, "ähnlicher Titel"
        if sc:
            out.append((sc, i, h))
    return out


def finde(s, items):
    k = kandidaten(s, items)
    if not k:
        return None, ""
    sc, i, h = max(k)
    return items[i], h


def zuordnen(soll, items):
    """Eins-zu-eins-Zuordnung (bester Score zuerst), damit ein GRIS-Eintrag nicht zwei Soll-Einträge 'erfüllt'."""
    alle = [(sc, si, i, h) for si, s in enumerate(soll) for sc, i, h in kandidaten(s, items)]
    zu, belegt = {}, set()
    for sc, si, i, h in sorted(alle, key=lambda x: -x[0]):
        if si not in zu and i not in belegt:
            zu[si] = (items[i], h)
            belegt.add(i)
    return zu


def pruefe(s, it, how):
    """Feldweise Kontrolle eines gefundenen Eintrags. Rückgabe: Liste {feld, soll, ist, ok, stufe}."""
    ch = []

    def add(feld, soll, ist, ok, stufe="fehler"):
        ch.append({"feld": feld, "soll": soll, "ist": ist, "ok": ok, "stufe": stufe})

    if how in ("Titelkopf", "ähnlicher Titel"):
        add("Titel", soll_titel(s), it["titel"] or it["text"][:90], False, "hinweis")
    add("Jahr", s.get("jahr"), it["jahr"], it["jahr"] == s.get("jahr"))
    if it["typ"]:
        add("Typ", s.get("typ"), it["typ"], it["typ"] == s.get("typ"))
    soll_doi = clean_doi(s.get("doi", ""))
    if soll_doi:
        ist = it["doi"] or (soll_doi if soll_doi in it["text"].lower() else "")
        if ist == soll_doi:
            add("DOI", soll_doi, ist, True)
        elif ist:
            add("DOI", soll_doi, ist, False, "hinweis")   # z. B. Concept- vs. Versions-DOI
        else:
            add("DOI", soll_doi, "fehlt in GRIS", False)
    aut = [nachname(a) for a in s.get("autoren") or []]
    if aut:
        if it["autoren"]:
            ist = [nachname(a) for a in it["autoren"]]
            add("Autor*innen", ", ".join(aut), ", ".join(ist), [n2(x) for x in aut] == [n2(x) for x in ist])
        elif s.get("typ") == "Herausgeberschaft":
            pass   # im GRIS-Zitat stehen nur die Herausgeber*innen; Autor*innen werden über BibTeX geprüft
        else:
            tx, pos, miss, ab = n2(it["text"]), [], [], 0
            for a in aut:          # der Reihe nach suchen, damit gleiche Nachnamen (zweimal Thiery) nicht auf dieselbe Stelle zeigen
                i = tx.find(n2(a), ab)
                if i >= 0:
                    pos.append(i); ab = i + 1
                else:
                    miss.append(a)
            ok = not miss
            add("Autor*innen", ", ".join(aut),
                "alle in Zitation, Reihenfolge passt" if ok else ("fehlen: " + ", ".join(m for m in miss if isinstance(m, str)) if miss else "Reihenfolge weicht ab"), ok)
    herg = [nachname(a) for a in s.get("herausgeber") or []] if s.get("typ") == "Herausgeberschaft" else []
    if herg and it["quelle"] != "bib":
        tx, miss, ab = n2(it["text"]), [], 0
        for a in herg:
            i = tx.find(n2(a), ab)
            if i >= 0:
                ab = i + 1
            else:
                miss.append(a)
        add("Herausgeber*innen", ", ".join(herg), "alle in Zitation, Reihenfolge passt" if not miss else "fehlen: " + ", ".join(miss), not miss)
    if it["access"] is not None and s.get("access"):
        add("Access", s["access"], it["access"] or "–", str(s["access"]).lower() == (it["access"] or ""))
    if it["flags"] is not None:
        sollf = {f for f in (s.get("flags") or []) if f in ("peer-reviewed", "invited", "international")}
        if sollf:
            add("Flags", ", ".join(sorted(sollf)), ", ".join(sorted(it["flags"])) or "–", sollf <= it["flags"])
    if s.get("typ") == "Vorlesung" and it["quelle"] != "bib":   # Zitat: Autor. Jahr. "Titel." Einrichtung, Ort. Semester.
        for feld, label in (("ort", "Einrichtung/Ort"), ("semester", "Semester")):
            if s.get(feld):
                add(label, s[feld], "im Zitat gefunden" if n2(s[feld]) in n2(it["text"]) else "nicht im Zitat gefunden", n2(s[feld]) in n2(it["text"]))
    ven = None if s.get("typ") == "Vorlesung" else (s.get("veranstaltung") or s.get("zeitschrift") or s.get("sammelwerk"))
    if ven and it["quelle"] != "bib":
        toks = [n2(w) for w in re.findall(r"\w{4,}", ven)]
        toks = [t for t in toks if t]
        tx = n2(it["text"])
        anteil = sum(t in tx for t in toks) / len(toks) if toks else 1
        add("Veranstaltung/Quelle", ven, "im Zitat gefunden" if anteil >= 0.6 else "nicht im Zitat gefunden", anteil >= 0.6, "hinweis")
    return ch


def soll_abgleich(soll, items):
    out = []
    zu = zuordnen(soll, items)
    for si, s in enumerate(soll):
        it, how = zu.get(si, (None, ""))
        if not it:
            out.append({"id": s["id"], "titel": soll_titel(s), "typ": s.get("typ"), "kat": kat.kurz(s), "kat_pfad": kat.pfad(s), "status": "fehlt", "wie": "", "checks": []})
            continue
        ch = pruefe(s, it, how)
        fehler = [c for c in ch if not c["ok"] and c["stufe"] == "fehler"]
        out.append({"id": s["id"], "titel": soll_titel(s), "typ": s.get("typ"), "kat": kat.kurz(s), "kat_pfad": kat.pfad(s),
                    "status": "pruefen" if fehler else "ok", "wie": how, "checks": ch,
                    "gefunden": (it["titel"] or it["text"])[:140]})
    return out


# --------------------------------------------------------------------------- Konsistenz
def konsistenz(bib_items, pdf_items):
    fehlt_pdf = []
    # pdftotext streut "JJJJ NN" (Jahr/Webanzeige) mitten in Zitate; GRIS-Jahr kann vom BibTeX-Jahr abweichen -> nur Titel vergleichen
    def pdf_n(p):
        return n2(re.sub(r"\b(?:19|20)\d{2} \d{2}\b", " ", p["text"]))
    pdf_tx = [pdf_n(p) for p in pdf_items]
    for b in bib_items:
        tn = n2(b["titel"])
        if not any(tn in tx for tx in pdf_tx):
            fehlt_pdf.append(b)
    bib_tn = [n2(b["titel"]) for b in bib_items]
    fehlt_bib = [p for p, tx in zip(pdf_items, pdf_tx) if not any(tn in tx for tn in bib_tn)]
    return fehlt_pdf, fehlt_bib


# --------------------------------------------------------------------------- Bericht
def rzeile(it):
    return f"{it['jahr'] or '????'} · {it['typ'] or '—'} · {(it['titel'] or it['text'])[:110]}"


def konsole(rep):
    L = []
    for q in rep["quellen"]:
        L += ["", f"=== {q['datei']}  ({q['art']}) : {q['anzahl']} Einträge, Bestand vorher {q['anzahl_alt']} ===",
              f"  unverändert {q['gleich']} | neu {len(q['neu'])} | entfernt {len(q['entfernt'])} | geändert {len(q['geaendert'])}"]
        if q["teilexport"]:
            L.append("  HINWEIS: Upload ist deutlich kleiner als der Bestand -> als Teilexport behandelt, 'entfernt' wird nicht bewertet.")
        for p in q["probleme"]:
            L.append(f"  ! {p}")
        for t, k in (("NEU", "neu"), ("GEÄNDERT", "geaendert"), ("ENTFERNT", "entfernt")):
            for x in q[k][:25]:
                if k == "geaendert":
                    L.append(f"  {t}: {x['neu']}  [{'; '.join(x['was'])}]")
                else:
                    L.append(f"  {t}: {x}")
            if len(q[k]) > 25:
                L.append(f"  … {len(q[k]) - 25} weitere {t}")
    L += ["", f"=== Nachtragsliste 2026 (neu_2026.yaml): {rep['soll_ok']} ok, {rep['soll_pruefen']} prüfen, {rep.get('soll_entschieden', 0)} entschieden (Umsetzung offen), {rep['soll_fehlt']} fehlen noch ==="]
    sym = {"ok": "OK     ", "pruefen": "PRUEFEN", "entschieden": "ENTSCH.", "fehlt": "FEHLT  "}
    for s in rep["soll"]:
        L.append(f"  {sym[s['status']]} {s['id']}: {s['titel'][:80]}" + (f"  [{s['wie']}]" if s["wie"] else ""))
        for c in s["checks"]:
            if not c["ok"] or c.get("akzeptiert"):
                L.append(f"            - {c['feld']}: erwartet '{c['soll']}', GRIS '{c['ist']}'" + ("  (Hinweis)" if c["stufe"] == "hinweis" else "")
                         + {"gris": "  => GRIS gilt: " + ("Abweichung vom Original akzeptiert" if c.get("akzeptiert") else "YAML anpassen"), "original": "  => Original gilt: in GRIS ändern"}.get(c.get("entscheidung"), ""))
    if any(s["status"] == "pruefen" for s in rep["soll"]):
        L += ["", "  -> Abweichungen einzeln entscheiden: python py\\abgleich.py"]
    if rep["bestand2026"]:
        b = rep["bestand2026"]
        L += ["", f"=== Bestand 2026 (gris_2026_stand.yaml): {b['gefunden']} von {b['gesamt']} gefunden ==="]
        for x in b["weg"]:
            L.append(f"  FEHLT im Export: {x}")
    if rep["konsistenz"]:
        k = rep["konsistenz"]
        L += ["", f"=== BibTeX <-> PDF: {len(k['bib_ohne_pdf'])} nur in BibTeX, {len(k['pdf_ohne_bib'])} nur im PDF ==="]
        L += [f"  nur BibTeX: {x}" for x in k["bib_ohne_pdf"][:15]] + [f"  nur PDF:    {x}" for x in k["pdf_ohne_bib"][:15]]
    return "\n".join(L)


CSS = """body{font:13px/1.45 system-ui,Segoe UI,Arial,sans-serif;margin:0;background:#f6f7fa;color:#1b1f2a}
header{background:#1f2f63;color:#fff;padding:10px 18px}header h1{margin:0;font-size:17px;font-weight:600}header a{color:#cdd7ff;font-size:12px;margin-right:12px}
main{padding:14px 18px;max-width:1300px}h2{font-size:15px;color:#1f2f63;margin:18px 0 6px}
table{width:100%;border-collapse:collapse;background:#fff;border:1px solid #d9dde6;margin-bottom:8px}
th{background:#e9edf6;text-align:left;padding:6px 8px}td{padding:6px 8px;border-top:1px solid #eceff5;vertical-align:top}
.chip{display:inline-block;font-size:11px;padding:1px 8px;border-radius:9px;margin:1px 3px 1px 0}
.ok{background:#dcfce7;color:#166534}.pr{background:#fef3c7;color:#92400e}.no{background:#fee2e2;color:#991b1b}.in{background:#e6eaf4;color:#333}
.kpi{display:flex;gap:10px;flex-wrap:wrap}.kpi div{background:#fff;border:1px solid #d9dde6;border-radius:8px;padding:8px 14px}.kpi b{font-size:20px;display:block}
.sub{color:#667;font-size:12px}
.bar{display:flex;flex-wrap:wrap;gap:8px;align-items:center;background:#fff;border:1px solid #d9dde6;border-radius:6px;padding:8px 10px;margin-bottom:10px}
.bar label{display:flex;flex-direction:column;font-size:12px;color:#555;gap:2px}
button{padding:4px 9px;border:1px solid #b9c0cf;background:#fff;border-radius:4px;cursor:pointer}button.sb:not(.on){opacity:.45}
select,input[type=search]{padding:4px 6px;border:1px solid #b9c0cf;border-radius:4px;font-size:13px}
details.st{background:#fff;border:1px solid #d9dde6;border-radius:6px;margin-bottom:10px}details.st>summary{padding:8px 10px;cursor:pointer;font-weight:600}
details.st table{margin:0;border:0}"""

FILTER_JS = """<script>
const sel = new Set(["pruefen","entschieden","fehlt","ok"]);
const q = id => document.getElementById(id);
function filt(){
  const t = q('ft').value, s = q('fq').value.trim().toLowerCase();
  const cnt = {pruefen:0, entschieden:0, fehlt:0, ok:0}, tot = {pruefen:0, entschieden:0, fehlt:0, ok:0};
  document.querySelectorAll('tr.r').forEach(r => {
    const st = r.dataset.s; tot[st]++;
    const show = sel.has(st) && (!t || r.dataset.t === t) && (!s || r.innerText.toLowerCase().includes(s));
    r.style.display = show ? '' : 'none'; if (show) cnt[st]++;
  });
  document.querySelectorAll('.n').forEach(e => { const k = e.dataset.n; e.textContent = (cnt[k] === tot[k] ? tot[k] : cnt[k] + ' / ' + tot[k]); });
  document.querySelectorAll('details.st').forEach(d => d.style.display = sel.has(d.dataset.s) && cnt[d.dataset.s] > 0 ? '' : 'none');
  q('fc').textContent = (cnt.pruefen + cnt.entschieden + cnt.fehlt + cnt.ok) + ' von ' + (tot.pruefen + tot.entschieden + tot.fehlt + tot.ok) + ' angezeigt';
}
document.querySelectorAll('button.sb').forEach(b => b.onclick = () => { const k = b.dataset.s; sel.has(k) ? sel.delete(k) : sel.add(k); b.classList.toggle('on', sel.has(k)); filt(); });
q('ft').onchange = filt; q('fq').oninput = filt;
q('fr').onclick = () => { sel.clear(); ['pruefen','entschieden','fehlt','ok'].forEach(k => sel.add(k)); document.querySelectorAll('button.sb').forEach(b => b.classList.add('on')); q('ft').value = ''; q('fq').value = ''; filt(); };
filt();
</script>"""


def h(s):
    return html.escape(str(s))


def html_bericht(rep):
    o = [f"<!DOCTYPE html><html lang='de'><head><meta charset='utf-8'><title>GRIS Validierung</title><style>{CSS}</style></head><body>",
         f"<header><h1>GRIS – Validierung des Exports ({h(rep['datum'])})</h1><a href='neu.html'>→ noch nachzutragen</a><a href='index.html'>→ Übersicht</a></header><main>",
         f"<div class='kpi'><div><b>{rep['soll_ok']}</b>angekommen</div><div><b>{rep['soll_pruefen']}</b>angekommen, prüfen</div>"
         f"<div><b>{rep.get('soll_entschieden', 0)}</b>entschieden, Umsetzung offen</div><div><b>{rep['soll_fehlt']}</b>fehlen noch</div></div>"]
    cls = {"ok": ("ok", "angekommen"), "pruefen": ("pr", "prüfen"), "entschieden": ("in", "entschieden"), "fehlt": ("no", "fehlt noch")}
    reihe = [("pruefen", "Angekommen, bitte prüfen (Abweichung noch nicht entschieden: python py\\abgleich.py)", True),
             ("entschieden", "Entschieden – Umsetzung offen (GRIS ändern oder YAML anpassen)", True),
             ("fehlt", "Fehlt noch", True), ("ok", "Angekommen", False)]
    typen = sorted({s["typ"] or "" for s in rep["soll"]})
    o.append("<h2>Nachtragsliste 2026</h2>")
    o.append("<div class='bar'><span>Status:</span>" +
             "".join(f"<button class='sb on' data-s='{k}'><span class='chip {cls[k][0]}'>{cls[k][1]}</span> <span class='n' data-n='{k}'></span></button>" for k, _, _ in reihe) +
             "<label>Typ <select id='ft'><option value=''>alle</option>" + "".join(f"<option>{h(t)}</option>" for t in typen) + "</select></label>"
             "<label>Suche <input type='search' id='fq' placeholder='Titel, ID, Abweichung …'></label>"
             "<button id='fr'>Zurücksetzen</button><span class='sub' id='fc'></span></div>")
    for k, titel, offen in reihe:
        rows = [s for s in rep["soll"] if s["status"] == k]
        c, t = cls[k]
        o.append(f"<details class='st' data-s='{k}'{' open' if offen else ''}><summary><span class='chip {c}'>{t}</span> {h(titel)} <span class='sub n' data-n='{k}'></span></summary>")
        o.append("<table><tr><th>Eintrag</th><th>Typ</th><th>Kategorie</th><th>Gefunden über</th><th>Abweichungen</th></tr>")
        for s_ in rows:
            ab_ = "<br>".join(f"<b>{h(x['feld'])}</b>: erwartet <code>{h(x['soll'])}</code>, GRIS <code>{h(x['ist'])}</code>"
                              + (" <span class='sub'>(Hinweis)</span>" if x["stufe"] == "hinweis" else "")
                              + {"gris": " <span class='chip ok'>GRIS gilt" + (" (Abweichung vom Original akzeptiert)" if x.get("akzeptiert") else " → YAML anpassen") + "</span>", "original": " <span class='chip pr'>Original gilt → in GRIS ändern</span>"}.get(x.get("entscheidung"), "")
                              for x in s_["checks"] if not x["ok"] or x.get("akzeptiert"))
            o.append(f"<tr class='r' data-s='{k}' data-t='{h(s_['typ'] or '')}'><td><b>{h(s_['titel'])}</b><div class='sub'>{h(s_['id'])}</div></td>"
                     f"<td>{h(s_['typ'])}</td><td title='{h(s_.get('kat_pfad', ''))}'>{h(s_.get('kat') or '–')}</td><td>{h(s_['wie'])}</td><td>{ab_}</td></tr>")
        o.append("</table></details>")
    o.append(FILTER_JS)
    for q in rep["quellen"]:
        o.append(f"<h2>{h(q['datei'])} <span class='sub'>({h(q['art'])}, {q['anzahl']} Einträge, Bestand vorher {q['anzahl_alt']})</span></h2>")
        o.append(f"<div class='kpi'><div><b>{q['gleich']}</b>unverändert</div><div><b>{len(q['neu'])}</b>neu</div>"
                 f"<div><b>{len(q['geaendert'])}</b>geändert</div><div><b>{len(q['entfernt'])}</b>entfernt</div></div>")
        if q["teilexport"]:
            o.append("<p class='sub'>Upload deutlich kleiner als der Bestand → Teilexport, „entfernt“ wird nicht bewertet.</p>")
        if q["probleme"]:
            o.append("<ul>" + "".join(f"<li>{h(p)}</li>" for p in q["probleme"]) + "</ul>")
        for titel, k in (("Neu seit dem letzten Stand", "neu"), ("Geändert", "geaendert"), ("Entfernt", "entfernt")):
            if q[k]:
                o.append(f"<h3 style='font-size:13px'>{titel} ({len(q[k])})</h3><table>")
                for x in q[k]:
                    o.append("<tr><td>" + (h(x["neu"]) + f"<div class='sub'>{h('; '.join(x['was']))}</div>" if k == "geaendert" else h(x)) + "</td></tr>")
                o.append("</table>")
    b = rep["bestand2026"]
    if b:
        o.append(f"<h2>Bestand 2026</h2><p>{b['gefunden']} von {b['gesamt']} Einträgen aus <code>gris_2026_stand.yaml</code> im Export gefunden.</p>")
        if b["weg"]:
            o.append("<table>" + "".join(f"<tr><td><span class='chip no'>fehlt im Export</span> {h(x)}</td></tr>" for x in b["weg"]) + "</table>")
    k = rep["konsistenz"]
    if k:
        o.append(f"<h2>BibTeX ↔ PDF</h2><p>{len(k['bib_ohne_pdf'])} nur in BibTeX, {len(k['pdf_ohne_bib'])} nur im PDF.</p><table>")
        o += [f"<tr><td><span class='chip in'>nur BibTeX</span> {h(x)}</td></tr>" for x in k["bib_ohne_pdf"]]
        o += [f"<tr><td><span class='chip in'>nur PDF</span> {h(x)}</td></tr>" for x in k["pdf_ohne_bib"]]
        o.append("</table>")
    o.append("</main></body></html>")
    return "\n".join(o)


# --------------------------------------------------------------------------- Übernahme
def uebernehmen(quellen, rep):
    for q in quellen:
        if q["art"] == "bib":
            if q["path"].resolve() != bo.BIB.resolve():
                shutil.copyfile(q["path"], bo.BIB)
            print(f"  übernommen: data/gris_export.bib ({len(q['items'])} Einträge)")
    for q in quellen:
        if q["art"] == "pdf":
            if Path(q["raw"]).resolve() != bo.RAW.resolve():
                shutil.copyfile(q["raw"], bo.RAW)
            bo.main()
        elif q["art"] == "xlsx":
            if len(q["entries"]) < TEIL_EXPORT_ANTEIL * rep["anzahl_bestand"]:
                print("  Excel ist ein Teilexport -> gris_alle.json bleibt unverändert.")
                continue
            for i, e in enumerate(q["entries"], 1):
                e["nr"] = i
            bo.OUT_JSON.write_text(json.dumps(q["entries"], ensure_ascii=False, indent=1), encoding="utf-8")
            bo.OUT_HTML.write_text(bo.build_html(q["entries"]), encoding="utf-8")
            print(f"  übernommen: data/gris_alle.json + docs/index.html ({len(q['entries'])} Einträge)")
    p = DATA / "erfasst.json"
    alt = json.loads(p.read_text(encoding="utf-8")) if p.exists() else {}
    for s in rep["soll"]:
        if s["status"] in ("ok", "pruefen", "entschieden"):
            alt[s["id"]] = {"status": "ok" if s["status"] == "ok" else "pruefen", "seit": alt.get(s["id"], {}).get("seit", HEUTE), "stand": HEUTE,
                            "offen": [f"{c['feld']}: erwartet {c['soll']}, GRIS {c['ist']}" + {"gris": " (entschieden: YAML anpassen)", "original": " (entschieden: in GRIS ändern)"}.get(c.get("entscheidung"), "")
                                      for c in s["checks"] if not c["ok"] and c["stufe"] == "fehler"]}
        else:
            alt.pop(s["id"], None)
    p.write_text(json.dumps(alt, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"  data/erfasst.json fortgeschrieben ({len(alt)} Einträge)")
    import build_neu
    build_neu.main()


# --------------------------------------------------------------------------- main
def main():
    try:
        sys.stdout.reconfigure(errors="replace")
    except Exception:
        pass
    ap = argparse.ArgumentParser(description="GRIS-Export validieren")
    ap.add_argument("dateien", nargs="*", help=".bib/.txt (BibTeX), .pdf (oder pdftotext-Textdatei), .xlsx/.csv; "
                    "ohne Angabe: gris.bib + Research_Information_System.xlsx aus data/export/<Hauptperson>/")
    ap.add_argument("--person", default=None, help="Ordnername in data/export/ (Standard: Hauptperson aus data/personen.yaml)")
    ap.add_argument("--original", action="store_true", help="zusätzlich Titel/Autor*innen/Jahr gegen die DOI-Metadaten (doi.org) prüfen (braucht Internet, Cache: data/original_cache.json)")
    ap.add_argument("--uebernehmen", action="store_true", help="Export als neuen Bestand übernehmen + neu.html neu bauen")
    a = ap.parse_args()

    haupt = bo.hauptperson()
    if a.person and a.person != haupt:
        sys.exit(f"{a.person}: Validierung gibt es nur für {haupt}. Für weitere Personen: python py\\personen.py {a.person}")
    if not a.dateien:
        ordner = DATA / "export" / haupt
        a.dateien = [str(p) for p in (ordner / "gris.bib", ordner / "Research_Information_System.xlsx",
                                      ordner / "Research_Information_System.pdf") if p.exists()]
        if not a.dateien:
            sys.exit(f"Keine Dateien angegeben und data/export/{haupt}/ ist leer.")
        print(f"Eingabe aus data/export/{haupt}/: " + ", ".join(Path(f).name for f in a.dateien))
    quellen = [erkenne_und_lies(f) for f in a.dateien]
    alle_alt = json.loads(bo.OUT_JSON.read_text(encoding="utf-8"))
    rep = {"datum": HEUTE, "anzahl_bestand": len(alle_alt), "quellen": [], "konsistenz": None, "bestand2026": None}

    for q in quellen:
        alt = baseline_items(q["art"])
        nur_neu, entfernt, geaendert, gleich = vergleiche(q["items"], alt)
        teil = len(q["items"]) < TEIL_EXPORT_ANTEIL * len(alt)
        rep["quellen"].append({
            "datei": q["datei"], "art": q["art"], "anzahl": len(q["items"]), "anzahl_alt": len(alt), "gleich": gleich,
            "neu": [rzeile(x) for x in nur_neu], "entfernt": [] if teil else [rzeile(x) for x in entfernt],
            "geaendert": [{"neu": rzeile(g["neu"]), "was": g["was"]} for g in geaendert],
            "teilexport": teil, "probleme": q["probleme"]})
        q["_neu_items"] = nur_neu + [g["neu"] for g in geaendert]

    # Soll-Abgleich gegen die Vereinigung aller hochgeladenen Quellen (beste Quelle gewinnt: pdf/xlsx vor bib)
    soll = yaml.safe_load((DATA / "neu_2026.yaml").read_text(encoding="utf-8")).get("eintraege") or []
    rang = {"pdf": 0, "xlsx": 0, "bib": 1}
    items = [it for q in sorted(quellen, key=lambda q: rang[q["art"]]) for it in q["items"]]
    ergebnis = soll_abgleich(soll, items)
    # Wenn BibTeX und PDF vorliegen: Autor*innen zusätzlich über BibTeX prüfen
    bibs = [q for q in quellen if q["art"] == "bib"]
    if bibs and len(quellen) > 1:
        for s, r in zip(soll, ergebnis):
            if r["status"] != "fehlt":
                it, how = zuordnen([s], bibs[0]["items"]).get(0, (None, ""))
                if it and it["autoren"]:
                    aut = [c for c in pruefe(s, it, how) if c["feld"] == "Autor*innen"]
                    r["checks"] += [dict(c, feld="Autor*innen (BibTeX)") for c in aut]
                    if any(not c["ok"] for c in aut):
                        r["status"] = "pruefen"
    # Original (DOI-Metadaten) gegen GRIS; offline nur mit Cache
    if a.original or (DATA / "original_cache.json").exists():
        for s, r in zip(soll, ergebnis):
            if r["status"] == "fehlt":
                continue
            it, how = zuordnen([s], items).get(0, (None, ""))
            oc = ab.original_checks(s, it, nachname)
            r["checks"] += oc
            if any(not c["ok"] for c in oc):
                r["status"] = "pruefen"
    # Entscheidungen (data/abgleich.yaml): entschiedene Abweichungen zählen nicht mehr als "offen prüfen"
    dec = ab.lade()
    for r in ergebnis:
        if r["status"] != "pruefen":
            continue
        fehl = [c for c in r["checks"] if not c["ok"] and c["stufe"] == "fehler"]
        for c in fehl:
            c["entscheidung"] = ab.gilt(dec, r["id"], c)
            if c["entscheidung"] == "gris" and c["feld"].endswith("(Original)"):
                c["ok"], c["akzeptiert"] = True, True   # GRIS gilt trotz Abweichung vom Original: bewusst akzeptiert
        fehl = [c for c in fehl if not c["ok"]]
        if not fehl:
            r["status"] = "ok"
        elif all(c["entscheidung"] for c in fehl):
            r["status"] = "entschieden"
    rep["soll"] = ergebnis
    rep["soll_ok"] = sum(r["status"] == "ok" for r in ergebnis)
    rep["soll_entschieden"] = sum(r["status"] == "entschieden" for r in ergebnis)
    rep["soll_pruefen"] = sum(r["status"] == "pruefen" for r in ergebnis)
    rep["soll_fehlt"] = sum(r["status"] == "fehlt" for r in ergebnis)

    # Bestand 2026 noch vollständig?
    st_p = DATA / "gris_2026_stand.yaml"
    if st_p.exists() and any(not q["teilexport"] for q in rep["quellen"]):
        stand = yaml.safe_load(st_p.read_text(encoding="utf-8")).get("eintraege") or []
        weg = [soll_titel(s) for s in stand if not finde(s, items)[0]]
        rep["bestand2026"] = {"gesamt": len(stand), "gefunden": len(stand) - len(weg), "weg": weg}

    # BibTeX <-> PDF
    pdfq = [q for q in quellen if q["art"] in ("pdf", "xlsx")]
    teil = {q["datei"] for q in rep["quellen"] if q["teilexport"]}
    if bibs and pdfq and pdfq[0]["datei"] not in teil and bibs[0]["datei"] not in teil:
        fb, fp = konsistenz(bibs[0]["items"], pdfq[0]["items"])
        rep["konsistenz"] = {"bib_ohne_pdf": [rzeile(x) for x in fb], "pdf_ohne_bib": [rzeile(x) for x in fp]}

    print(konsole(rep))
    (DATA / "validierung.json").write_text(json.dumps(rep, ensure_ascii=False, indent=1), encoding="utf-8")
    (ROOT / "docs" / "validierung.html").write_text(html_bericht(rep), encoding="utf-8")
    print("\n-> docs/validierung.html, data/validierung.json")
    if a.uebernehmen:
        print("\nÜbernahme:")
        uebernehmen(quellen, rep)
    else:
        print("(Zum Übernehmen als neuen Bestand: gleiche Dateien nochmal mit --uebernehmen)")


if __name__ == "__main__":
    main()
