# Christmas Tracker

Shared gift tracker for Abigail and Annabelle.

- **Page:** `index.html`, served by GitHub Pages.
- **Data:** the "Christmas Tracker 2026" Google Sheet (tabs `Items` and `Meta`).
- **Saving:** `apps-script/Code.gs`, deployed as a Google Apps Script web app bound to the sheet. Its URL goes in `config.js`.
- **Access:** a family passcode, stored only in the Apps Script's script properties (`PASSCODE`). It is never in this repo.

Daily jobs (run by Claude scheduled tasks) sync Abigail's Google Doc into the sheet, check sale prices, and send the sale emails.

## Changing the passcode
Apps Script editor > Project Settings > Script properties > edit `PASSCODE`. Everyone will be asked for the new one.

## Updating the Apps Script
Paste the new `Code.gs`, then Deploy > Manage deployments > edit (pencil) > Version: New version > Deploy. The URL stays the same.
