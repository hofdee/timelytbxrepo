# Keeping the dashboard and form fast as data grows

**Form (index.html):** collapsed cars are a one-line row; only the open car builds its full card. One car redraws at a time and the cursor is kept. At 40 cars: ~37 KB / ~600 elements instead of ~866 KB / ~15,900.

**Dashboard read script (`all`):**
- Stage Transitions is read from the bottom up, only the last 45 days (`ST_WINDOW_DAYS_`), and only once per refresh (it used to be read in full, more than once). A car that has been in the workshop longer than that shows its time as "≥ 45d".
- The whole answer is cached for 60 s (`ttw_all_v1`). The **↻ Refresh** button and "mark survey sent" skip the cache (`fresh=1`). The "Updated hh:mm" shown is the server's time.
- Follow-ups: sent surveys drop off the dashboard after 30 days and unsent ones more than 90 days overdue (rows stay in the sheet). Before, every follow-up ever was sent on every refresh.
- Customer data is deliberately NOT kept in the browser between visits (the dashboard shows skeleton boxes + a top loading bar instead).

**Measured on a synthetic sheet (40 cars/day, mock Google Sheets):** one year of history → 2.5 M cells read per refresh before, ~0.3 M now and flat as history grows; a refresh inside 60 s reads nothing.
