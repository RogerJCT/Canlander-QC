# Canlander QC metagame

Public stats site for the Canlander QC scene: metagame by archetype and color, player profiles,
event standings with decklists, and the Year End qualifying-points race.

## How the data gets here

The page loads `data.json`, a snapshot of three tabs of the **Canlander QC - Public Reporting Data**
Google Sheet (Public Results, Public Events, Public QP), published to the web as CSV. Visitors never
wait on Google, so the page opens instantly.

The snapshot is refreshed by the **Update data** GitHub Action:

- **Automatically** on Monday and Thursday evenings (Toronto time).
- **By hand** whenever you like: open the repository's **Actions** tab, pick **Update data** on the
  left, click **Run workflow**, then **Run workflow** again. The site shows the new data a minute or
  two after it finishes.

If nothing changed in the sheet, the run does nothing. The page footer shows the date of the last update.

## Files

- `index.html` — the whole site (layout, styles and code in one file)
- `data.json` — the data snapshot (written by the Action; don't edit by hand)
- `scripts/update_data.py` — fetches the sheet and writes `data.json`
- `.github/workflows/update-data.yml` — the schedule and the manual button
- `.nojekyll` — tells GitHub Pages to serve the files as they are

## Changing the data source or schedule

The CSV links are at the top of `scripts/update_data.py` (`PUB` and `TABS`). If a tab is
re-published, its `gid` number may change; update it there. The schedule is the `cron` line in the
workflow file (times are UTC).
