#!/usr/bin/env python3
"""Holt Metadaten (Beschreibung, Lizenz, Releases, Contributors, CITATION.cff, Zenodo-Badge) für alle
github.com-URLs in data/neu_2026.yaml und schreibt data/repo_meta.json.

Windows cmd, im Repo-Root (eine Zeile):
    pip install pyyaml requests && python py\\fetch_repo_meta.py
Optional gegen das API-Limit:  set GITHUB_TOKEN=ghp_...  (vorher in derselben Zeile mit && verketten)
"""
import base64
import json
import os
import re
from pathlib import Path

import requests
import yaml

ROOT = Path(__file__).resolve().parent.parent
HDR = {"Accept": "application/vnd.github+json"}
if os.environ.get("GITHUB_TOKEN"):
    HDR["Authorization"] = "Bearer " + os.environ["GITHUB_TOKEN"]


def get(url):
    r = requests.get(url, headers=HDR, timeout=30)
    return r.json() if r.ok else None


def main():
    eintraege = yaml.safe_load((ROOT / "data" / "neu_2026.yaml").read_text(encoding="utf-8"))["eintraege"]
    out = {}
    for e in eintraege:
        m = re.match(r"https://github\.com/([^/]+)/([^/#?]+)", e.get("url", ""))
        if not m:
            continue
        o, r = m.groups()
        base = f"https://api.github.com/repos/{o}/{r}"
        info = get(base) or {}
        rel = get(base + "/releases") or []
        con = get(base + "/contributors") or []
        cff = get(base + "/contents/CITATION.cff")
        readme = get(base + "/readme")
        txt = base64.b64decode(readme["content"]).decode("utf-8", "replace") if readme and "content" in readme else ""
        zen = re.findall(r"10\.5281/zenodo\.\d+", txt)
        out[e["id"]] = {
            "repo": f"{o}/{r}",
            "beschreibung": info.get("description"),
            "lizenz": (info.get("license") or {}).get("spdx_id"),
            "erstellt": info.get("created_at"),
            "letzter_push": info.get("pushed_at"),
            "sprache": info.get("language"),
            "topics": info.get("topics"),
            "releases": [{"tag": x["tag_name"], "datum": x["published_at"]} for x in rel[:5]],
            "contributors": [c["login"] for c in con],
            "citation_cff": base64.b64decode(cff["content"]).decode("utf-8", "replace") if cff and "content" in cff else None,
            "zenodo_dois_im_readme": sorted(set(zen)),
        }
        print("ok", o + "/" + r, out[e["id"]]["lizenz"], len(rel), "Releases")
    (ROOT / "data" / "repo_meta.json").write_text(json.dumps(out, ensure_ascii=False, indent=1), encoding="utf-8")
    print("geschrieben: data/repo_meta.json")


if __name__ == "__main__":
    main()
