# Trip Split – Google Sheets setup and owner guide

The live app stores everything in the **Trip Split** Google Sheet owned by
**midlumidlaj02@gmail.com**, through the "Trip Split backend" Apps Script web app.
The app is already connected (`SHEET_URL` in `index.html`).

## How deleting works (safe by design)

- **Nobody can wipe the trip from the app.** There is no "Clear everything", and
  the backend refuses a `clear` request even if someone calls the URL directly.
- **Deletes are soft.** Deleting an expense or traveler only sets `Status` to
  `Deleted` and records `Deleted by` / `Deleted at` in the sheet. The row stays.
- **Undo.** After a delete the app shows an **Undo** button for 8 seconds.
- **Bring something back later (owner).** In the sheet, find the row and clear its
  `Status`, `Deleted by` and `Deleted at` cells. It reappears in the app within 5 s.
- **Daily backup.** `backup()` copies both tabs into hidden
  `Backup YYYY-MM-DD …` tabs and keeps the last 7 days. It runs from a daily
  trigger (Apps Script → Triggers → `backup`, Time-driven, Day timer).
  To restore: right-click the tab bar → show the hidden backup tab → copy rows back.
- "Deleted by" is the name the person picked in the app. It isn't verified,
  so treat it as a hint, not proof.

## Starting a new trip (owner only)

Do it in the Google Sheet, not in the app:

1. **File → Make a copy** to keep the old trip (name it e.g. `Trip Split – Goa 2026`).
2. In the original sheet, delete rows 2 and below in **People** and **Expenses**
   (keep the header row).
3. Everyone reloads the app. It starts empty, same link.

## Setting it up from scratch (only if you ever rebuild it)

1. Create a Google Sheet, then open <https://script.new> in the same account.
2. Paste this project's `Code.gs`, set `SHEET_ID` to the new sheet's ID
   (from its URL `/spreadsheets/d/<ID>/edit`), and **Save**.
3. Pick `setup` → **Run** → allow the permission prompt.
4. **Deploy → New deployment → Web app**, Execute as **Me**, access **Anyone** →
   copy the `/exec` URL into `SHEET_URL` in `index.html`.
5. Add the daily `backup` trigger (see above).

## Updating the backend

After editing `Code.gs`, paste it into the Apps Script editor, save, then
**Deploy → Manage deployments → ✏️ Edit → Version: New version → Deploy**.
This keeps the same URL. Don't create extra deployments. If one exists, archive
it, because an old deployment keeps running old code.
