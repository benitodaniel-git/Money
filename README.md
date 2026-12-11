# Money tracker

A personal money app that runs on iPhone and Android and is free to host on GitHub Pages. It covers expenses and income in INR, AUD, GBP and QAR, budgets and limits, EMI loans with full schedules and part payments, lending with reminders, recurring bills, savings goals, analytics, Excel export and a Google Sheet that syncs both ways.

Your data never goes into this repository. It stays on your phone, plus your own Google Sheet if you connect one.

## 1. Put it online (GitHub Pages, about 3 minutes)

1. Sign in at github.com and create a new **public** repository, for example `money-tracker`.
2. Choose **Add file → Upload files** and drag in every file from this folder, including `sw.js`, the icons and `.nojekyll`. Then select **Commit changes**.
3. Go to **Settings → Pages**. Under *Build and deployment*, set Source to **Deploy from a branch**, Branch to **main** and folder to **/ (root)**, then select **Save**.
4. About a minute later the app is live at `https://YOUR-USERNAME.github.io/money-tracker/`.

## 2. Install it on your phone

- **iPhone:** open the link in **Safari**, tap **Share**, then **Add to Home Screen**.
- **Android:** open the link in **Chrome**, tap **⋮**, then **Install app** (or **Add to Home screen**).

It opens full-screen like a normal app and works offline. Each phone keeps its own data. To use the same data on more than one device, connect the Google Sheet below and use **Load everything from sheet** on the second device.

## 3. Connect a Google Sheet (two-way sync, optional)

The steps are also in the app under **More → Excel & Google Sheets**, which has a **Copy script** button.

1. On a computer, open <https://sheets.new> to create a blank Google Sheet.
2. Choose **Extensions → Apps Script**, delete the sample code and paste in everything from `Code.gs`.
3. In the app, tap **Generate**, copy the secret and paste it between the quotes on the `SECRET` line in the script. Save.
4. Choose **Deploy → New deployment → Web app**. Set *Execute as* to **Me** and *Who has access* to **Anyone**, then select **Deploy** and allow access.
5. Paste the Web app URL into the app and tap **Save & test**.
6. Optional: in Apps Script, pick `setupDailyEmail` and select **Run** to get a morning email when something is due.

After that:

- Every change in the app reaches the sheet within a few seconds.
- Edits to the **Transactions**, **EMI loans**, **Part payments** and **Lending** tabs come back into the app within about 15 seconds while it's open. Their headers are green. To add something new, leave the ID cell empty.
- **File → Download → Microsoft Excel** gives you an .xlsx copy at any time, and the app's **Download Excel** button does the same offline.
- The sheet works in the Google Sheets app on iPhone and Android too.

If you edit `Code.gs` later, go to **Deploy → Manage deployments → ✏️ → Version: New version** so the URL stays the same.

## Files

| File | What it is |
| --- | --- |
| `index.html` | The whole app |
| `sw.js`, `manifest.webmanifest`, icons | Make it installable and work offline |
| `Code.gs` | Google Apps Script for the sheet sync and daily email |
| `.nojekyll` | Tells GitHub Pages to serve the files as they are |
