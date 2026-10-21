"""Pobiera aktualny harmonogram I roku lekarskiego (niestacjonarne) ze strony UMB
i generuje docs/index.html z planem dla wybranej grupy + zajęć wspólnych.

Użycie: python build.py [--force] [--offline]
  --force    przebuduj stronę nawet jeśli plik się nie zmienił
  --offline  nie pobieraj nic, użyj data/plan.xlsx
"""
import datetime as dt
import hashlib
import io
import json
import re
import sys
import time
import urllib.error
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
HISTORY = ROOT / "data" / "history.json"
SCHEDULE = ROOT / "data" / "schedule.json"
OUT = ROOT / "docs" / "index.html"
UA = {"User-Agent": "Mozilla/5.0 (plan-grupa4 updater)"}


def http_get(url, attempts=4):
    # The UMB server occasionally times out – retry with growing delays
    for i in range(attempts):
        try:
            with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=60) as r:
                return r.read()
        except (urllib.error.URLError, TimeoutError, ConnectionError) as e:
            if i == attempts - 1:
                raise
            print(f"Retry {i + 1}/{attempts - 1} for {url}: {e}", file=sys.stderr)
            time.sleep(30 * (i + 1))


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


def parse_subjects(ws):
    """Tabelka u góry arkusza: przedmioty, liczba godzin, liczebność grup, gdzie się odbywają."""
    head = next((c for row in ws.iter_rows(max_row=40) for c in row
                 if str(c.value or "").strip().lower() == "liczba godzin"), None)
    if head is None:
        return []
    labels = {}
    for r in (head.row, head.row + 1):
        for c in ws[r]:
            v = str(c.value or "").strip().lower()
            if v:
                labels[v] = c.column
    hours = [("W", "w"), ("W-online", "w-online"), ("Ćw", "ćw"), ("S", "s"), ("S-online", "s-online")]
    size_col = next((c for k, c in labels.items() if k.startswith("liczeb")), None)
    where_col = next((c for k, c in labels.items() if k.startswith("jednostka")), None)
    subjects = []
    r = head.row + 2
    while str(ws.cell(r, 2).value or "").strip():
        name, _, note = str(ws.cell(r, 2).value).strip().partition(" - ")
        where = str(ws.cell(r, where_col).value or "").strip() if where_col else ""
        where = re.sub(r"\s+", " ", re.sub(r"^Zajęcia odbywają się\s+", "", where))
        m = re.match(r"(.*?)\s+[–-]\s+(ul\..*)$", where)
        unit, address = (m[1], m[2]) if m else (where, "")
        num = lambda c: ws.cell(r, c).value if c and isinstance(ws.cell(r, c).value, (int, float)) else None
        subjects.append({"name": name.strip(), "note": note.strip(),
                         "hours": {lab: num(labels.get(key)) for lab, key in hours},
                         "size": num(size_col), "unit": unit.strip(), "address": address.strip()})
        r += 1
    return subjects


def parse(ws):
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


TYPES = {"W": "wykład", "Ćw": "ćw.", "S": "sem."}
WEEKDAYS = ["pon", "wt", "śr", "czw", "pt", "sob", "nd"]
WEEKDAYS_FULL = ["poniedziałek", "wtorek", "środa", "czwartek", "piątek", "sobota", "niedziela"]


def describe(text):
    """Rozbija tekst komórki na (rodzaj, przedmiot, szczegóły) – jak parse() w template.html."""
    t = text
    m = re.match(r"^\((W|Ćw|S)\)\s*", t)
    kind = TYPES[m[1]] if m else ""
    t = t[m.end():] if m else t
    t = re.sub(r"\s*-\s*\d{1,2}\.\d{2}\s*-\s*\d{1,2}\.\d{2}", "", t)
    details = []
    if re.search(r"-\s*ONLINE", t, re.I):
        details.append("online")
    if re.search(r"KOLOKWIUM", t, re.I):
        details.append("kolokwium")
    t = re.sub(r"\s*-\s*(ONLINE|KOLOKWIUM|wykład)", "", t, flags=re.I)
    room = re.search(r"\s*-\s*((?:Sala|Abecadło).*)$", t, re.I)
    if room:
        details.append(room[1].strip())
        t = t[:room.start()]
    return kind, t.strip(), details


def hm(m):
    return f"{m // 60}:{m % 60:02d}"


def flatten(data):
    return [(d["date"], e["s"], e["e"], e["t"]) for w in data for d in w["days"] for e in d["ev"]]


def diff(old, new):
    """Lista zmian (dla grupy 4 + wspólnych) między dwiema wersjami planu."""
    from collections import Counter, defaultdict
    a, b = Counter(flatten(old)), Counter(flatten(new))
    removed = sorted((a - b).elements())
    added = sorted((b - a).elements())
    day = lambda iso: dt.date.fromisoformat(iso)
    key = lambda ev: describe(ev[3])[:2]
    label = lambda ev: (lambda k, n, _: f"{n} ({k})" if k else n)(*describe(ev[3]))
    slot = lambda ev: f"{WEEKDAYS_FULL[day(ev[0]).weekday()]} {hm(ev[1])}–{hm(ev[2])}"
    ddmm = lambda iso: day(iso).strftime("%d.%m")

    groups = defaultdict(list)  # (rodzaj, przedmiot, opis) -> daty
    # 1) para usunięte/dodane tego samego przedmiotu: przeniesienie lub zmiana godzin/szczegółów
    for r in list(removed):
        cands = [x for x in added if key(x) == key(r) and abs((day(x[0]) - day(r[0])).days) <= 14]
        if not cands:
            continue
        x = min(cands, key=lambda x: (abs((day(x[0]) - day(r[0])).days), abs(x[1] - r[1])))
        removed.remove(r)
        added.remove(x)
        before, after = set(describe(r[3])[2]), set(describe(x[3])[2])
        extra = ", ".join([f"teraz: {d}" for d in sorted(after - before)] +
                          [f"już nie: {d}" for d in sorted(before - after)])
        if (r[0], r[1], r[2]) == (x[0], x[1], x[2]):
            groups[("ZMIANA", label(x), f"{slot(x)} · {extra}")].append(ddmm(x[0]))
        elif r[0] == x[0]:
            groups[("GODZINY", label(x), f"{WEEKDAYS_FULL[day(x[0]).weekday()]} {hm(r[1])}–{hm(r[2])} → {hm(x[1])}–{hm(x[2])}"
                    + (f" · {extra}" if extra else ""))].append(ddmm(x[0]))
        else:
            groups[("PRZENIESIONE", label(x), f"{slot(r)} → {slot(x)}" + (f" · {extra}" if extra else ""))].append(
                f"{ddmm(r[0])} → {ddmm(x[0])}")
    for r in removed:
        groups[("ODWOŁANE", label(r), slot(r))].append(ddmm(r[0]))
    for x in added:
        groups[("NOWE", label(x), slot(x))].append(ddmm(x[0]))
    order = ["PRZENIESIONE", "GODZINY", "ZMIANA", "NOWE", "ODWOŁANE"]
    return [{"kind": k, "subject": s, "what": w, "dates": dates}
            for (k, s, w), dates in sorted(groups.items(), key=lambda g: (order.index(g[0][0]), g[0][1], g[0][2]))]


def render(data, meta, history):
    page = (ROOT / "template.html").read_text()
    for k, v in {"__DATA__": data, "__META__": meta, "__HISTORY__": history}.items():
        page = page.replace(k, json.dumps(v, ensure_ascii=False))
    OUT.parent.mkdir(exist_ok=True)
    OUT.write_text('<!doctype html>\n<html lang="pl">\n<head>\n<meta charset="utf-8">\n'
                   '<meta name="viewport" content="width=device-width, initial-scale=1">\n'
                   + page.replace("<div class=\"wrap\">", "</head>\n<body>\n<div class=\"wrap\">", 1)
                   + "\n</body>\n</html>\n")


def main():
    force = "--force" in sys.argv
    meta = json.loads(META.read_text()) if META.exists() else {}
    history = json.loads(HISTORY.read_text()) if HISTORY.exists() else []
    old = json.loads(SCHEDULE.read_text()) if SCHEDULE.exists() else None
    if "--offline" in sys.argv:
        ws = openpyxl.load_workbook(XLSX).active
        data = parse(ws)
    else:
        try:
            url = find_latest_url()
            blob = http_get(url)
        except (urllib.error.URLError, TimeoutError, ConnectionError) as e:
            # Server unreachable: keep the current page, the next scheduled run will try again
            print(f"::warning::UMB site unreachable, skipping update: {e}")
            return
        sha = hashlib.sha256(blob).hexdigest()
        if sha == meta.get("sha256") and not force:
            print("Bez zmian:", url)
            return
        ws = openpyxl.load_workbook(io.BytesIO(blob)).active
        data = parse(ws)  # najpierw parsowanie – przy błędzie nic nie nadpisujemy
        if sha != meta.get("sha256"):
            meta = {"url": url, "file": urllib.parse.unquote(url.rsplit("/", 1)[-1]), "sha256": sha,
                    "downloaded": dt.date.today().isoformat()}
            version = file_date(meta["file"])
            meta["version"] = version.strftime("%d.%m.%Y") if version != dt.date.min else "?"
            history.insert(0, {"date": meta["downloaded"], "version": meta["version"], "url": url,
                               "first": old is None, "changes": diff(old, data) if old else []})
            XLSX.parent.mkdir(exist_ok=True)
            XLSX.write_bytes(blob)
    meta["subjects"] = parse_subjects(ws)
    META.write_text(json.dumps(meta, ensure_ascii=False, indent=2) + "\n")
    HISTORY.write_text(json.dumps(history, ensure_ascii=False, indent=1) + "\n")
    SCHEDULE.write_text(json.dumps(data, ensure_ascii=False) + "\n")
    render(data, meta, history)
    print(f"Zbudowano {OUT.relative_to(ROOT)} z {meta.get('file')} ({len(data)} tygodni)")
    if history and history[0]["date"] == meta.get("downloaded"):
        for c in history[0]["changes"]:
            print(f"  {c['kind']}: {c['subject']} – {c['what']} [{', '.join(c['dates'])}]")


if __name__ == "__main__":
    main()
