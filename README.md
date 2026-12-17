# Canlander QC metagame

Public stats site for the Canlander QC scene: metagame by archetype and color, player profiles,
event standings with decklists, and the Year End qualifying-points race.

## How the data gets here

The page reads three tabs of the **Canlander QC - Public Reporting Data** Google Sheet, published to
the web as CSV (Public Results, Public Events, Public QP). That sheet imports from the private
database, so the site updates on its own after each event is entered — there is nothing to rebuild.

If Google can't be reached, the page falls back to `data.json`, a snapshot of the same three tabs.
It only needs refreshing if you want the fallback to be current.

## Files

- `index.html` — the whole site (layout, styles and code in one file)
- `data.json` — fallback snapshot
- `.nojekyll` — tells GitHub Pages to serve the files as they are

## Changing the data source

The CSV links are near the top of the script in `index.html` (`PUB` and `CSV`). If a tab is
re-published, its `gid` number may change; update it there.
