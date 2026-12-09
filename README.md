# Garage Workshop System

Vehicle job tracking, sign-offs, custodian performance, finance and HR for a workshop.
Pages run on Vercel; data lives in a Google Sheet behind two Google Apps Script web apps.
Everything garage-specific (name, stages, sign-offs, currency, …) is edited in the sheet — see `docs/GARAGE_SETUP.md`.

```
web/               the four pages (form, dashboard, finance, HR) — deployed by Vercel
scripts/write/     Apps Script 1 — receives form data, writes the sheet, sends the daily email
scripts/read/      Apps Script 2 — serves the dashboard, finance, HR and form lookups
template/          clean Google Sheet template for a new garage
docs/              setup guide
```

The two scripts are **separate Apps Script projects**. Never put both in one project (they share function names).

## Vercel (pages)
1. vercel.com → Add New → Project → import this repo.
2. Framework Preset: **Other**. Build command: *none*. Output directory: `web` (already set in `vercel.json`).
3. Every push to `main` redeploys. Pages are at `/` (the foreman form, `web/index.html`), `/workshop_dashboard.html`, `/workshop_finance.html`, `/workshop_hr.html`.
4. Another garage = another Vercel project from the same repo (their script URLs are typed into the app's settings, not the code).

## Apps Script (scripts)
One-time setup on your computer:
```
npm i -g @google/clasp
clasp login
# turn on the Apps Script API: https://script.google.com/home/usersettings
```
For each script folder (`scripts/write`, `scripts/read`):
1. Copy `.clasp.json.example` to `.clasp.json` and put that project's **Script ID** in it
   (Apps Script editor → Project Settings → Script ID). `.clasp.json` is git-ignored.
2. In that project: Project Settings → Script properties → add **`SHEET_ID`** = the Google Sheet's ID.
3. Upload: `cd scripts/write && clasp push` (answer `y` if it asks about the manifest).
4. Make the change live without changing the URL:
   `clasp deployments` (copy the web app deployment id), then `clasp deploy -i <deploymentId> -d "what changed"`.
   (Or in the editor: Deploy → Manage deployments → Edit → New version.)

Check `timeZone` in `scripts/*/appsscript.json` matches the garage before the first push.

## Never commit
PINs, tokens, real staff lists or the live sheet. Those stay in the Google Sheet (Config tab).
