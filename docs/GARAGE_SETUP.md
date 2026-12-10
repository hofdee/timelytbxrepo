# Setting up a new garage

Everything garage-specific lives in the Google Sheet. No code changes.

## One-time setup (per garage)
0. **Use `Garage_Workshop_Template.xlsx`, not the TTW sheet.** It is a clean copy (no vehicles, history or TTW PINs). Upload it to the garage's own Google Drive, open with Google Sheets, then File → Save as Google Sheets.
1. Give the garage its own two Apps Scripts (paste `apps_script_form.gs` and `apps_script_dashboard.gs`) and its own Netlify site (the four HTML pages).
2. In **each** script's own Apps Script project: Project Settings → Script properties → add `SHEET_ID` = the new sheet's ID (the long code in the sheet's address bar). The code itself no longer contains the sheet ID.
3. The template already contains the Config, Stages and Job Types tabs. (Only for an *existing* sheet such as TTW's: run **setupGarageConfig** once in the write script to add them; it never overwrites anything.)
4. Edit Config, Stages and Job Types for the garage (below).
5. Deploy both scripts as web apps (Anyone), open each page, and paste the script URLs when asked. In the form's settings, enter the Form Access Token you set in Config.
6. Run **setupTriggers** once to start the daily report.

Changes to Config/Stages/Job Types reach the pages within about 5 minutes (the scripts cache them) and phones pick them up next time the page loads online.

## Config sheet settings
| Setting | Meaning |
|---|---|
| Workshop Name | Shown on every page, in emails and in WhatsApp messages |
| Currency Symbol | e.g. `$`, `KSh`, `R` — used in finance alerts and emails |
| Country Dialing Code | digits only, e.g. `263`. A number starting with 0 becomes code + rest |
| Work Day Start / End | whole hours, 24h (e.g. 8 and 17). Used for custodian performance hours |
| Working Days | `Mon,Tue,Wed,Thu,Fri,Sat` or `Mon-Fri` |
| Senior Chargehand Role | exact role name of the person who oversees all departments |
| Form Access Token, PINs, emails, thresholds | as before |

## Stages sheet (one row per stage, in workflow order)
| Column | Meaning |
|---|---|
| Stage ID | short unique code, no spaces (e.g. `service`). Don't change once jobs exist |
| Stage Name | shown on the form and dashboard |
| Short Code | 2–4 letters shown in job-type chains |
| Owned By | `Reception` = this stage is done at the reception desk (the reception device sends the car on after it). Blank = workshop. Older sheets without this column treat the stage with ID `reception` as Reception |
| Active | Blank or Yes = in use. No = retired: not offered for new jobs, rework or Custom, but cars already on it can finish and old data stays readable |
| Section | groups stages for the daily totals boxes, the dashboard bars and trend columns. Blank = not counted. Stages sharing a Section name are counted together |
| Summary Code | short prefix for the Done/Bal columns in Daily Summary (e.g. `SV` → "SV Done"). Blank = uses the Section name |
| Department | the team for this stage. Must match the Department column in the staff table. Used for the custodian list, who can sign, and rework "responsible section". Blank = no team (e.g. reception) |
| Chargehand Role | exact role name of this stage's chargehand. Blank = no custodian/estimate/performance tracking for this stage |
| Sign-off Roles | roles that must sign before the job moves on, separated by `;` (Chargehand Role of the stage counts as "any chargehand in that Department") |
| Colour | hex colour for the dashboard (optional) |
| Customer Message | WhatsApp sent to the customer when the stage is done. Blank = none |
| Ops Message | message for the ops team. Blank = a standard update line |

Message placeholders: `{customer}` `{owner}` `{reg}` `{job}` `{workshop}` `{stage}` `{date}`.

## Job Types sheet
| Column | Meaning |
|---|---|
| Job Type ID / Name | e.g. `svc` / Full Service |
| Stages | Stage IDs in order, separated by commas |
| Kind | blank = normal, `Rework` = the customer-complaint flow (its Stages are the rework pipeline), `Custom` = lets the foreman pick stages by hand |

## Staff table (Config)
Roles must match the Stages sheet text exactly (Sign-off Roles / Chargehand Role). Department must match the Stages sheet Department. Use the Senior role name from Config for the all-department person, with Department `All`.

## Notes
- The last stage of a job type is treated as the hand-over to the customer (the form's "Collected" step).
- Changing stage IDs while vehicles are in the workshop will confuse those vehicles — change names/roles freely, IDs only between busy periods.
- The Daily Summary sheet adds columns on the right for any new Section; existing columns are matched by name.
- Rework/on-hold messages to customers are still fixed wording in the form (they are not per-stage).


## Reception and workshop on separate devices (optional)
In the form's settings, **This device is used at** chooses Workshop or Reception on each device (reception can be a phone and a desktop at once).
- Reception adds the car, gets the reception sign-offs (e.g. Customer Service and Security) and taps **Send to workshop**. It appears on the **Incoming** sheet and in the foreman's Incoming list.
- The workshop device taps **Accept**; the car enters its list at the first workshop stage. Sign-offs already given at reception are not asked again; the rest (e.g. Foreman, Senior Chargehand) are signed there.
- Only the workshop device sends the daily report, so devices never overwrite each other. A garage with one device just leaves the setting on Workshop.
- Both Apps Scripts must be redeployed (New version) for this. The `Incoming` sheet is created automatically; run **setupGarageConfig** once on an existing sheet to add the Owned By column.


## Stage order, rework and custom jobs
- **The order of rows on the Stages sheet is the workshop order.** Rework and Custom jobs sort their stages by it.
- **Rework** follows the stages listed on its Job Types row (the fixed ones: receiving, handover, car wash, collection). The sections ticked as responsible add their stages in between, so the car goes straight to the section of concern. Mechanics brings Road Test with it. A department already covered by a fixed stage (Car Wash) adds nothing.
- While a rework is running, **＋ Add another section** on the car adds more sections. It needs a PIN from the Workshop Foreman or the Senior Chargehand, goes in workshop order after the current stage, and stops being offered once the car reaches the car wash.
- **Custom** jobs always include the stages listed on the Custom row (by default Car Wash and Collection); those boxes are ticked and locked.

## Splitting Stripping & Fitting (existing sheets)
Run `migrateStripFit` once in the write script's editor (take a copy of the sheet first). It adds the Active column, the Stripping and Fitting stages, retires the old combined stage, and updates the job types that used it. Running it again changes nothing. Then, in the Config staff list, add a Chargehand – Stripping (department Stripping) and a Chargehand – Fitting (department Fitting), and move each technician to one of the two departments. New garages starting from the template already have all of this.
