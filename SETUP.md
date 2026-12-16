# Expenses Tracker — setup guide (about 10 minutes)

You only do this once. Everything is free and lives in **your own Google account**.

> Use a **personal** Google account (Gmail), not a work or school one.

## 1. Create the spreadsheet
1. Open **https://sheets.new** (this creates a blank Google Sheet).
2. Rename it (top-left) to **Expenses Tracker**.

## 2. Add the app code
1. In the Sheet menu: **Extensions → Apps Script**. A code editor opens in a new tab.
2. Rename the project (top-left, "Untitled project") to **Expenses Tracker**.
3. You'll see a file called `Code.gs`. Delete everything in it and paste in the full contents of **Code.gs**.
4. Click the **+** next to "Files" → **HTML**. Name it exactly **Index** (the editor adds `.html`).
   Delete what's in it and paste in the full contents of **Index.html**.
5. Click the **Save** icon (💾) or press Ctrl/Cmd + S.
6. *(Optional)* ⚙️ **Project Settings** → set **Time zone** to *(GMT+05:30) India Standard Time*.

## 3. Run setup once (this grants permission)
1. In the **Files** list on the left, click **Code.gs** so it's the file open in the editor.
   (The Run button and the function dropdown only appear while a `.gs` file is open. They're hidden or greyed out when `Index.html` is open.)
2. Look at the toolbar just above the code: **↶ ↷ 💾 ▶ Run  Debug  [function name ▾]**.
   The dropdown is the box right after **Debug**. It shows a function name, such as `doGet`. Click it and choose **setup**, then click **▶ Run**.
   *Can't find it?* Skip this step. Step 4 (Deploy) asks for the same permission, and the tabs are created the first time you open the app.
3. Google asks for permission → **Review permissions** → pick your account.
4. You'll see *"Google hasn't verified this app"*. That's normal for a script you wrote yourself.
   Click **Advanced → Go to Expenses Tracker (unsafe) → Allow**.
   (The app can only reach the spreadsheet it's attached to.)
5. Go back to the Sheet: you'll now see **Transactions**, **Categories** and **Rules** tabs.

## 4. Publish it as a private web app
1. In the Apps Script editor: **Deploy → New deployment**.
2. Click the ⚙️ next to "Select type" → **Web app**.
3. Fill in:
   - Description: `v1`
   - **Execute as: Me**
   - **Who has access: Only myself**   ← this keeps it private
4. Click **Deploy** and copy the **Web app URL** (it ends in `/exec`).

## 5. Open it on your laptop and phone
- **Laptop:** open the URL and bookmark it.
- **Phone:** open the URL in Chrome while signed in to the same Google account → ⋮ menu → **Add to Home screen**.
  It opens like an app, and the layout is built for phone screens, so you don't need desktop mode.
- If you see *"Sorry, unable to open the file at this time"*, your browser is signed in to several Google accounts.
  Open the link in a browser profile (or incognito window) that's signed in to **only** this account.

## Using it
- **+ button** → add cash or other manual entries (amount → category → Save).
- **Import** → upload the SBI statement Excel file (OnlineSBI → My Accounts & Profile → Account Statement → Excel).
  It's safe to upload overlapping months: rows already imported are skipped.
- **To review** → payees without a category, grouped. Tap a category once and the app remembers it.
- **Settings** → rename or add categories, set monthly budgets, manage rules, back up.

## When I send you an update
1. Paste the new `Code.gs` and/or `Index.html` into the editor and save.
2. **Deploy → Manage deployments** → ✏️ (edit) → Version: **New version** → **Deploy**.
   The URL stays the same.

## Keep it private
- Don't share the spreadsheet or the Apps Script project.
- Keep "Who has access" set to **Only myself**.
- Use **Settings → Back up now** every so often. It saves a dated copy of the Sheet in your Google Drive.
