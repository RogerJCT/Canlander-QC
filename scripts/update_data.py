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
import urllib.request

PUB = ("https://docs.google.com/spreadsheets/d/e/2PACX-1vSH1oxwv70TBvK4br8ASHgIcx7KxRyUG9egnMYezDov-PZj8K5nHGOuf1IBiIOlaCwa5oQrj8qqStvP"
       "/pub?single=true&output=csv&gid=")
TABS = {"results": "0", "events": "51212", "qp": "1636738501"}
OUT = pathlib.Path(__file__).resolve().parent.parent / "data.json"


def fetch(gid):
    with urllib.request.urlopen(PUB + gid, timeout=60) as r:
        text = r.read().decode("utf-8-sig")
    rows = [row for row in csv.reader(io.StringIO(text)) if any(v != "" for v in row)]
    return rows


def main():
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
