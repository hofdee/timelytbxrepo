# Staging environment — setup and daily use

Staging is a full second copy of the chain: **its own Google Sheet, its own two Apps Script projects (read and write), and its own front-end address**. Production is never touched until you promote a change that already worked in staging.

```
feature branch ──► staging branch ──► Vercel staging address ─┐
                       │                                       ├─ staging sheet (practice copy)
                       └─► deploy.sh staging ─► staging scripts┘
tested OK ──► main ──► Vercel production ; deploy.sh prod ──► production scripts ──► production sheet
```

The pages keep the script links in each device's own storage (per web address), so a device that opens the staging address has its own settings and can never write to production by accident.

## One-time setup

### 1. Staging sheet
1. In Google Sheets, open the production sheet and choose **File > Make a copy**. Name it `TTW STAGING`. Keep it private (share only with yourself and testers).
2. In its **Config** tab add two rows: `Environment` = `staging` and `Test Email` = your own address. From now on every email the system sends from staging goes only to that address (subject starts `[STAGING]`, the body says who it would have gone to). If `Test Email` is blank, emails are dropped.
3. Change every PIN in the staging copy (Dashboard PIN, Finance PIN, HR PIN, the staff PINs on the Staff tab and the Finance Personnel PINs) so a staging PIN never opens production.
4. After the scripts exist (step 2), run `stagingAnonymise` once from the **write** staging script. It replaces owner phone numbers, clears WhatsApp links and scrubs phone numbers inside the Incoming payloads. It refuses to run unless `Environment` is `staging`. Names and registration numbers are kept, so staging is still real-looking; only share the staging sheet with people allowed to see customer names.

### 2. Two Apps Script projects for staging
1. Create two new standalone Apps Script projects: `TTW Staging Write` and `TTW Staging Read`. Paste in `scripts/write/apps_script_form.gs` and `scripts/read/apps_script_dashboard.gs` (and the matching `appsscript.json` if you show the manifest). After this, `deploy.sh` keeps them up to date.
2. In **both** projects: Project Settings > Script properties > add `SHEET_ID` = the id of the **staging** sheet (the long part of its address).
3. In **both** projects: Deploy > New deployment > Web app > Execute as **Me**, access **Anyone**. Authorise when asked. In the write project, also run `setupBackupTrigger` only if you want to test backups (they go to a folder named `TTW Backups - <name> [STAGING]` and the email goes to Test Email).
4. (If the projects are still blank, fill in the two staging `scriptId` values and run `./deploy/deploy.sh staging all --first` to push the code before creating the deployments.) Note, for each project, the **script id** (Project Settings > IDs) and the **deployment id** (the long id inside the web app link `https://script.google.com/macros/s/<DEPLOYMENT_ID>/exec`).
5. Copy `deploy/environments.json` to `deploy/environments.local.json` (git-ignored; the repo is public, never commit real ids) and fill in the four staging values. Fill the four `prod` values too (your existing production scripts) so `deploy.sh prod` works. Keep the two blocks separate; mixing them up is the one mistake that matters.
6. Install and log in to clasp once (`npm i -g @google/clasp`, `clasp login`). Enable the Apps Script API at https://script.google.com/home/usersettings.

Do **not** run `setupTriggers` on staging unless you are testing the daily report or survey emails (they are redirected, but they still run).

### 3. Staging front-end on Vercel
1. `git checkout main && git pull && git checkout -b staging && git push -u origin staging`.
2. In Vercel: the project's production branch stays `main`; the `staging` branch gets its own preview address automatically, shown on the Deployments page. The stable one looks like `<project>-git-staging-<team>.vercel.app`. Pages served from an address containing `staging` show an orange **STAGING** ribbon.
3. Vercel Settings > Deployment Protection: if previews ask people to log in to Vercel, turn Vercel Authentication off for preview deployments (the PINs still protect the system) or give testers access. Optionally attach a custom name such as `staging.yourdomain` to the `staging` branch under Settings > Domains.
4. On the first device, open the staging address, then paste the staging **read** and **write** web app links where the pages ask for them. These are stored only for that address. On a custom staging name that does not contain the word "staging", open any page once with `?env=staging` to turn the ribbon on for that device.

## Everyday flow
1. Work on a feature branch; merge it into `staging`.
2. `./deploy/deploy.sh staging` (both scripts; or add `read` / `write`). Vercel publishes the staging pages by itself when the branch is pushed.
3. Test on the staging address with a staging device. Anything that changes the sheet layout or migrates data (for example `migrateStripFit`) is run on the staging sheet **first**.
4. When it behaves: `git checkout main && git merge staging && git push`, wait for Vercel production, then `./deploy/deploy.sh prod`. The script refuses unless you are on a clean `main` that matches `origin/main`, shows the commit, and asks you to type `prod`.
5. After a production deploy, tap **retry now** on one device if the form shows unsynced changes.

## Keeping staging fresh
Make a new copy of the production sheet from time to time (it picks up real-looking data), set `Environment`, `Test Email` and the PINs again, run `stagingAnonymise`, and point the two staging scripts at it by changing their `SHEET_ID`.

## What staging does not cover
- WhatsApp: the pages only build `wa.me` links that open when someone taps them; staging does not send any itself. Do not tap them with real numbers.
- Drive and email permissions are per Google account. Run the staging scripts as the same account that owns the staging sheet.
