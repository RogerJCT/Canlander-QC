# Canlander QC metagame

Public stats site for the Canlander QC scene: metagame by archetype and color, player and deck
profiles, event standings with decklists, and the Year End qualifying-points race.

## How the data gets here

The page loads `data.json`, a snapshot of three tabs of the **Canlander Stats Database v4.1**
(Report Results, Report Events, QP Standings), published to the web as CSV. Only those three tabs
are published; the update fails on purpose if the whole database ever is. Visitors never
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
- `apps-script/` — the database's Apps Script (the copy in this repository is the master)
- `.github/workflows/deploy-script.yml` — copies `apps-script/` into the database's script project
- `.nojekyll` — tells GitHub Pages to serve the files as they are

## Changing the data source or schedule

The CSV links are at the top of `scripts/update_data.py` (`PUB` and `TABS`). If a tab is
re-published, its `gid` number may change; update it there. The schedule is the `cron` line in the
workflow file (times are UTC).

## The database script

`apps-script/Canlander.gs` is the script behind the **Canlander** menu in the database. Change it
here, not in the Apps Script editor, so every version is kept.

**Automatic install (once set up):** each change to `apps-script/` on `main` is pushed to the
script project by the **Deploy Apps Script** Action. One-time setup:

1. Turn on the Apps Script API at https://script.google.com/home/usersettings.
2. On a computer with Node.js, run `npx @google/clasp@2.4.2 login` and sign in with the account that owns the database.
3. In this repository, add two Actions secrets (Settings -> Secrets and variables -> Actions):
   `CLASPRC_JSON` (the contents of the `.clasprc.json` file that login created in your home folder)
   and `SCRIPT_ID` (Apps Script editor -> Project Settings -> Script ID).
4. Run **Deploy Apps Script** from the Actions tab.

A deploy replaces every file in the script project with the contents of `apps-script/`.

**Without the setup:** open Extensions -> Apps Script in the database and paste in `Canlander.gs`.
