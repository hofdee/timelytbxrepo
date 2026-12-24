# Security — Phase 1 (what changed and how to roll it out)

**What it does**
- **Lockout:** 5 wrong PINs (Dashboard, Finance, HR, a finance person, a staff sign-off) shut that gate for 15 minutes, even for the right PIN. 30 wrong form tokens shut the token gate. If a real user is locked out, run `clearPinLocks` in the Apps Script editor (read script and/or write script).
- **Form token on every write:** the daily report and reception hand-offs now need the Form Access Token. The form adds it automatically when it sends. Config `Enforce Form Token` = `no` switches this off (emergency only).
- **PINs out of the web address:** the pages send PIN/token requests as POST. Config `Allow PIN In URL` = `no` makes the read script refuse the old GET style. Leave it blank (= yes) until every device has loaded the new pages, then set it to `no`.
- **No markup from data:** `<` and `>` in anything typed on a phone or stored in the sheet are replaced by full-width look-alikes (＜ ＞) on the way in and out, and registration numbers are cleaned before they go into buttons.
- **Default-settings warning:** the dashboard shows a red banner while a PIN or the Form Access Token is still a factory default (the repo is public, so those are known).

**Roll-out order (production)**
1. Merge to `main` → Vercel updates the pages. Open the form on each phone once while online (the app updates itself).
2. `./deploy/deploy.sh prod` (read + write scripts) and re-deploy both web apps.
3. Change any default PIN/token in the Config sheet. If you change the Form Access Token, re-enter it on each device (form → Settings).
4. Later, when every device has the new pages: set `Allow PIN In URL` = `no`.

**Known limits (Phase 2)** the offline sign-in pack still lets someone holding the form token try to crack staff PINs offline; one shared form token for all devices; staff PINs are plain text in the Config sheet.
