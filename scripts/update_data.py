"""Refresh data.json from the published Google Sheet tabs.

Run by .github/workflows/update-data.yml (twice a week, or by hand from the Actions tab).
Writes data.json only when the sheet data changed, so unchanged runs make no commit.
Exits with an error, leaving data.json alone, if a tab can't be read or looks empty.
"""
import csv
import datetime
import io
import json
import pathlib
import sys
import urllib.error
import urllib.request

PUB = ("https://docs.google.com/spreadsheets/d/e/2PACX-1vTvgiQaszgUUVkSVuy_f6r9yD9aeG5m3dE4NvdcX9TD1LoLqD7MgOvRxzhj4XPJaVfFroH4wr9hs3ry"
       "/pub?single=true&output=csv&gid=")
# Tabs of the Canlander Stats Database published to the web: Report Results, Report Events, QP Standings.
TABS = {"results": "51201", "events": "51202", "qp": "550569136"}
# A private tab (the raw Results sheet). If it can be downloaded, the whole database is published.
PRIVATE_CHECK_GID = "721448203"
OUT = pathlib.Path(__file__).resolve().parent.parent / "data.json"


def fetch(gid):
    with urllib.request.urlopen(PUB + gid, timeout=60) as r:
        text = r.read().decode("utf-8-sig")
    rows = [row for row in csv.reader(io.StringIO(text)) if any(v != "" for v in row)]
    return rows


def private_tab_exposed():
    try:
        with urllib.request.urlopen(PUB + PRIVATE_CHECK_GID, timeout=60) as r:
            return "text/csv" in r.headers.get("Content-Type", "")
    except urllib.error.HTTPError:
        return False


def main():
    if private_tab_exposed():
        sys.exit("The whole database is published to the web, not just the three report tabs. "
                 "In the database: File > Share > Publish to web > Published content & settings, "
                 "tick only Report Results, Report Events and QP Standings.")
    new = {name: fetch(gid) for name, gid in TABS.items()}
    for name in ("results", "events"):
        if len(new[name]) < 2:
            sys.exit(f"The {name} tab came back empty; keeping the current data.json.")
    old = json.loads(OUT.read_text(encoding="utf-8")) if OUT.exists() else {}
    if all(old.get(k) == v for k, v in new.items()):
        print("No changes in the sheet.")
        return
    old_counts = {k: len(old.get(k, [])) for k in TABS}
    data = {"asOf": datetime.date.today().isoformat(), **new}
    OUT.write_text(json.dumps(data, ensure_ascii=False, separators=(",", ":")) + "\n", encoding="utf-8")
    print("Updated data.json:", {k: f"{old_counts[k] - 1} -> {len(new[k]) - 1} rows" for k in TABS})


if __name__ == "__main__":
    main()
