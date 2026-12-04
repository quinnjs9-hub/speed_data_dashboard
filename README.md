# Speed camera dashboard: Main Street Northbound, Orono ME

An interactive dashboard of SafePace Pro speed camera reports from Oct 14, 2025 to Nov 1, 2026: traffic volume, speeds, share of drivers over the limit, hourly patterns and the full speed distribution.

**View it:** open the GitHub Pages link for this repository (Settings → Pages shows it).

## How it works

- `Speed Camera Data - Consolidated.xlsx` is the central data file. Its *Notes* sheet explains the sources, unit conversions and caveats.
- `index.html` is the dashboard. When opened from a web address, it reads the workbook from the same folder, so **to update the dashboard, upload a new version of the workbook with the same file name**.
- The speed limit box (25 mph by default) recalculates every "over the limit" figure.

## Running it on your own computer (Windows)

Download the repository, then double-click `Open Dashboard.cmd`. It serves the folder on `localhost` and opens the dashboard, which refreshes whenever the workbook is saved. You can also open `dashboard.html` in Chrome or Edge and use **Open Excel file…**.

`build-snapshot.ps1` makes a single self-contained page with the data built in (`share/index.html`), for sharing where the workbook can't go along.
