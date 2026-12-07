# Connect Trip Split to Google Sheets

Do these steps while signed in to the Google account that should own the data
(midlaj2636@gmail.com). Use a private/incognito window or the account switcher
so the sheet is created in that account and not another one.

1. **Create the sheet.** Go to <https://sheets.new> and name it `Trip Split`.
2. **Open Apps Script.** In the sheet: **Extensions → Apps Script**.
3. **Paste the backend.** Delete what's in `Code.gs` there, paste the full
   contents of this project's `Code.gs`, and press **Save** (💾).
4. **Create the tabs.** In the function dropdown pick `setup`, press **Run**,
   and approve the permission prompt (Advanced → Go to project → Allow).
   The sheet now has `People` and `Expenses` tabs.
5. **Deploy as a web app.** **Deploy → New deployment** → gear icon → **Web app**:
   - Execute as: **Me (midlaj2636@gmail.com)**
   - Who has access: **Anyone**

   Press **Deploy** and copy the **Web app URL** (ends in `/exec`).
6. **Connect the app.** In `index.html`, find
   `var SHEET_URL="PASTE_YOUR_APPS_SCRIPT_URL_HERE";` and paste the URL
   between the quotes.
7. Open `index.html` (or host it, e.g. GitHub Pages / Netlify) — the badge in
   the top right should say **Synced**.

## Notes

- Everyone with the app link can read and add expenses. Only the
  midlaj2636 account can open the sheet itself unless you share it.
- If you edit `Code.gs` later, use **Deploy → Manage deployments → Edit →
  Version: New version** so the same URL picks up the change.
- You can edit rows directly in the sheet; the app refreshes every 5 seconds.
  Keep `Split between` as comma-separated names that match the `People` tab.
