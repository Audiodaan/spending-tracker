# Spending tracker

A small installable web app for logging spending, income and savings against monthly limits and
yearly budgets. Data is stored in a Google Sheet, reached through a Google Apps Script web app.

- `index.html`, `styles.css`, `app.js`: the app (no build step).
- `sw.js`, `manifest.webmanifest`, `icons/`: make it installable and usable offline.
- `apps-script/Code.gs`: paste this into the sheet's Apps Script editor (setup steps are at the top of the file).

No personal data or keys are stored in this repository. The sheet address and secret key are
entered once in the app and kept on each device only.

## Updating the Apps Script

When `apps-script/Code.gs` changes: open the sheet, Extensions > Apps Script, replace all of Code.gs with the new
file and save. Then Deploy > Manage deployments > pencil icon > Version: "New version" > Deploy.
The web app address stays the same, so nothing changes in the app.
