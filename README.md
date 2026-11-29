# SmartFleetDX Insights - Report Allocation Timesheet

A password-protected, single-file HTML dashboard generated from your SharePoint master Excel sheet.

## Files
| File | Purpose |
|---|---|
| `build_dashboard.py` | The backend script: reads the Excel, encrypts the data, writes `docs/index.html` |
| `template.html` | The dashboard design (HTML/CSS/JS) - edit this to change charts/layout |
| `config.json` | Settings: source file, working hours, 60% limit, column names, map positions |
| `assets/logo.png` | **Put the SmartFleetDX logo here** (png/svg/jpg), then re-run the script |
| `docs/index.html` | The output you publish |

## Setup (once)
    pip install -r requirements.txt

## Weekly refresh
1. Update the Excel on SharePoint as usual.
2. Run (the OneDrive-synced copy of the file is the simplest source):

       python build_dashboard.py --source "C:/Users/<you>/BIA GROUP/<site>/Master sheet - Report Allocation.xlsx"

   Set the password with `--password`, the `SFDX_PASSWORD` environment variable, or type it when prompted.
   Tip: put the path in `config.json` -> `"source"` so you can just run `python build_dashboard.py`.
3. Upload/copy `docs/index.html` to your host (it replaces the previous version).

To automate: schedule the command weekly with Windows Task Scheduler (or cron), and have the output folder be the published folder.
A direct SharePoint "anyone with the link" URL can also be passed to `--source` (untested: tenants with sign-in-required links need the synced-file route).

## Publishing
`docs/index.html` is a static file - host it anywhere: Azure Static Web Apps, GitHub Pages, Netlify, an IIS/Apache/Nginx intranet site, or an Azure Storage static website.
It must be served over **https** (or opened locally) for the password decryption to work.
(SharePoint document libraries download HTML files instead of displaying them, so use one of the hosts above.)

## How the password works
The data is encrypted (AES-256-GCM, key derived from the password with PBKDF2) *inside* the HTML file, so without the password the numbers are unreadable even if someone views the page source. One shared password: choose a long passphrase and change it by rebuilding with a new one.

## Business rules (change in config.json)
- Allocation limit = `allocation_limit` (0.6) x working hours (`work_hours_per_week` 40, monthly = 40 x 52 / 12 = 173.3 h, override with `work_hours_per_month`). **Check that 40 h/week matches your real working time.**
- "Site team" is excluded from the person chart (`non_person_pics`).
- Contract = unique Customer + Site. SLA = SLA+, SLA-, SLA?. Blank/None/TBC = "not classified".
- Map pins sit at country centre; add countries in `country_positions` when you add a new country to the sheet.
- If you rename a column in Excel, update `columns` in config.json.
- The map uses Leaflet + CARTO tiles loaded from the internet in the viewer's browser.

## Fully automatic refresh (no Python on your PC)
See **AZURE_SETUP.md**. `sfdx-function.zip` is the ready-to-deploy Azure Function; run `python package_function.py` to rebuild it after any change.

## No Azure? Use GitHub (free)
See **GITHUB_SETUP.md**. The folder `.github/workflows/refresh.yml` + `refresh_site.py` rebuild and publish the dashboard every hour.
