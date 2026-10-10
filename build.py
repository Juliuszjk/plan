"""Pobiera aktualny harmonogram I roku lekarskiego (niestacjonarne) ze strony UMB
i generuje docs/index.html z planem dla wybranej grupy + zajęć wspólnych.

Użycie: python build.py [--force] [--offline]
  --force    przebuduj stronę nawet jeśli plik się nie zmienił
  --offline  nie pobieraj nic, użyj data/plan.xlsx
"""
import datetime as dt
import hashlib
import json
import re
import sys
import urllib.parse
import urllib.request
from pathlib import Path

import openpyxl

GROUP = 4
LIST_URL = "https://www.umb.edu.pl/s,160/Harmonogramy_zajec"
# "/i_rok_..." – ukośnik odcina "ii_rok_..."
LINK_RE = re.compile(r'href="([^"]*/i_rok_lekarski_niestacjonarny[^"]*\.xlsx)"', re.I)

ROOT = Path(__file__).resolve().parent
XLSX = ROOT / "data" / "plan.xlsx"
META = ROOT / "data" / "meta.json"
OUT = ROOT / "docs" / "index.html"
UA = {"User-Agent": "Mozilla/5.0 (plan-grupa4 updater)"}


def http_get(url):
    with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=60) as r:
        return r.read()


def file_date(name):
    m = re.search(r"(\d{2})\.(\d{2})\.(\d{4})", name)
    return dt.date(int(m[3]), int(m[2]), int(m[1])) if m else dt.date.min


def find_latest_url():
    html = http_get(LIST_URL).decode("utf-8", "replace")
    links = sorted(set(LINK_RE.findall(html)), key=lambda u: file_date(urllib.parse.unquote(u)))
    if not links:
        sys.exit("Nie znaleziono linku do planu I roku niestacjonarnego na " + LIST_URL)
    return urllib.parse.urljoin(LIST_URL, links[-1])


def minutes(label):
    h, m = re.match(r"\s*(\d{1,2})[.:](\d{2})", str(label)).groups()
    return int(h) * 60 + int(m)


def parse(path):
    ws = openpyxl.load_workbook(path).active
    merged = {}
    for m in ws.merged_cells.ranges:
        for r in range(m.min_row, m.max_row + 1):
            for c in range(m.min_col, m.max_col + 1):
                merged[(r, c)] = m

    def value(r, c):
        m = merged.get((r, c))
        return ws.cell(m.min_row, m.min_col).value if m else ws.cell(r, c).value

    weeks = {}
    for hr in range(1, ws.max_row + 1):
        if str(ws.cell(hr, 1).value or "").strip().upper() != "GRUPA NIESTACJONARNA":
            continue
        # wiersze z godzinami pod nagłówkiem grup
        rows = []
        r = hr + 1
        while re.match(r"\s*\d{1,2}[.:]\d{2}", str(ws.cell(r, 1).value or "")):
            rows.append(r)
            r += 1
        # kolumny tygodni: każda zaczyna się od grupy 1
        starts = [c for c in range(2, ws.max_column + 1) if ws.cell(hr, c).value == 1]
        for wi, c0 in enumerate(starts):
            c1 = starts[wi + 1] - 1 if wi + 1 < len(starts) else ws.max_column
            groups = {ws.cell(hr, c).value: c for c in range(c0, c1 + 1)}
            col = groups.get(GROUP)
            date = ws.cell(hr - 1, c0).value
            if col is None or not isinstance(date, dt.datetime):
                continue
            events, seen = [], set()
            for r in rows:
                m = merged.get((r, col))
                if m:
                    if m.coord in seen:
                        continue
                    seen.add(m.coord)
                    text, last, span = ws.cell(m.min_row, m.min_col).value, min(m.max_row, rows[-1]), (m.min_col, m.max_col)
                else:
                    text, last, span = ws.cell(r, col).value, r, (col, col)
                if not text or not str(text).strip():
                    continue
                common = (span[0] <= c0 and span[1] >= c1) or len(
                    {str(value(r, c)).strip() for c in range(c0, c1 + 1)}) == 1
                events.append({"t": str(text).strip(), "s": minutes(ws.cell(r, 1).value),
                               "e": minutes(ws.cell(last, 1).value) + 15, "common": common})
            week = weeks.setdefault(wi, {"n": wi + 1, "days": []})
            week["days"].append({"date": date.strftime("%Y-%m-%d"), "ev": events})
    data = [weeks[k] for k in sorted(weeks)]
    for w in data:
        w["days"].sort(key=lambda d: d["date"])
    if not data or not any(d["ev"] for w in data for d in w["days"]):
        sys.exit("Parser nie znalazł żadnych zajęć – format arkusza mógł się zmienić.")
    return data


def main():
    force = "--force" in sys.argv
    meta = json.loads(META.read_text()) if META.exists() else {}
    if "--offline" not in sys.argv:
        url = find_latest_url()
        blob = http_get(url)
        sha = hashlib.sha256(blob).hexdigest()
        if sha == meta.get("sha256") and not force:
            print("Bez zmian:", url)
            return
        XLSX.parent.mkdir(exist_ok=True)
        XLSX.write_bytes(blob)
        meta = {"url": url, "file": urllib.parse.unquote(url.rsplit("/", 1)[-1]), "sha256": sha,
                "downloaded": dt.date.today().isoformat()}
    data = parse(XLSX)
    version = file_date(meta.get("file", ""))
    meta["version"] = version.strftime("%d.%m.%Y") if version != dt.date.min else "?"
    META.write_text(json.dumps(meta, ensure_ascii=False, indent=2) + "\n")
    page = (ROOT / "template.html").read_text()
    page = page.replace("__DATA__", json.dumps(data, ensure_ascii=False)).replace(
        "__META__", json.dumps(meta, ensure_ascii=False))
    OUT.parent.mkdir(exist_ok=True)
    OUT.write_text('<!doctype html>\n<html lang="pl">\n<head>\n<meta charset="utf-8">\n'
                   '<meta name="viewport" content="width=device-width, initial-scale=1">\n'
                   + page.replace("<div class=\"wrap\">", "</head>\n<body>\n<div class=\"wrap\">", 1)
                   + "\n</body>\n</html>\n")
    print(f"Zbudowano {OUT.relative_to(ROOT)} z {meta.get('file')} ({len(data)} tygodni)")


if __name__ == "__main__":
    main()
