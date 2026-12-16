# Backlog import and nightly backup

## Backlog import
1. Give the person doing the entry `web/templates/Vehicle_Backlog_Template.xlsx` (also downloadable from the import page).
2. Open `/workshop_import.html` on the deployed site, paste the write-script and dashboard-script links (they are remembered from the other pages on the same device), enter the management PIN, choose the filled-in file and press **Check**. Rows with an error are listed with what to fix; nothing is written yet.
3. Press **Import**. Cars with `Collected = No` and a Current Stage are written to Vehicle History **and** Stage Transitions (day id `backlog-<REG>`), plus Rework Log for rework cars, so they appear on the live pipeline and come back on the foreman form via "check the server for missing cars". Estimates go to Job Costing (first figure kept as the original), costs to Cost Entries, invoices to Revenue, payments to Payments. One line per import is added to an **Import Log** tab.
4. Running the same file again adds nothing twice: cars, estimates and invoices already present are skipped (tick "update" to overwrite them); cost and payment lines already present are never duplicated.

Server side: write script `backlogImport_` (POST `{action:'backlog_import', mode:'preview'|'commit', pin, overwrite, vehicles, estimates, costs, invoices, payments}`, Dashboard PIN).

## Export
`Download export (Excel)` on the same page reads the read script's `backlog_export` action (Dashboard PIN) and saves the five data tabs in the template layout, so they can be imported again.

## Nightly backup
Write script: run **`setupBackupTrigger`** once from the Apps Script editor (authorises Drive + email, sets the daily trigger, takes the first copy). `nightlyBackup` then copies the Google Sheet into a Drive folder `TTW Backups - <workshop name>`, deletes copies older than `Backup Keep Days` (default 90; only files named `<workshop name> backup yyyy-mm-dd …`), and emails the workbook as .xlsx to `Backup Emails` (default: `Management Emails`). A failed backup emails a "BACKUP FAILED" notice. Optional Config rows: `Backup Emails`, `Backup Keep Days`, `Backup Hour` (default 23).
The page also has **Back up now** and **Show last backup**.
