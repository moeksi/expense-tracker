# Expense Tracker

A free, private, single-user expense-tracking Progressive Web App, installed on an Android phone's home screen. Log expenses by photo (receipt), voice note, or typed text; Google Gemini extracts the structured data, and a Google Apps Script backend writes it into an existing, formula-driven Google Sheet. No backend server, no third-party SaaS in the data path, no ongoing cost.

## Features

- **Three ways to log an expense:** take a photo of a receipt, attach a screenshot/gallery image, record a voice note (English or Arabic), or type it directly.
- **AI extraction with model fallback:** Google Gemini (free tier) reads the input and returns date, amount, description, category, and payment method. `gemini-2.5-flash` is always tried first (with one quick retry if busy); other free models are used only if it is busy, out of free quota or unavailable. The model list is editable in Settings.
- **Exact quoted descriptions:** text typed inside quotation marks (`"..."`, `“...”`, `«...»`) becomes the description exactly as written, instead of the AI's wording.
- **Photo editing before reading:** rotate, crop, and hide confidential areas (solid black box or marker) before a photo is sent to the AI or saved to Drive.
- **One workbook per year, pay-cycle months:** each year has its own Google Sheet. From 22 December 2026, a month runs from the 22nd to the 21st (22 Dec - 21 Jan is "January"), so 22-31 December belong to the next year's workbook. Settings holds one Apps Script URL per year, and the app and the backend both apply the same rule (`CYCLE_START_DAY`, `CYCLE_FROM` in `index.html` and `apps-script/Code.gs`; change both together).
- **Date checks:** entries dated in the future, in a year with no workbook set up, or on an impossible date (e.g. 31/02) are rejected with an explanation. The backend also rejects any entry whose year doesn't match its workbook.
- **Duplicate warning:** if an entry with the same date and amount already exists in the sheet, the app asks before logging it.
- **Result that stays on screen:** the success or failure message stays until you tap OK, and only says "Logged successfully" after the sheet confirms the row is there.
- **Edit before logging:** every entry lands on a preview screen where all fields can be corrected before it's saved.
- **Raw Input trail:** the original receipt photo (as a Drive link, in `Expense Receipts/<year>`) or the exact wording you typed/said is saved alongside every entry, so you can always check what the AI extracted it from.
- **Web App passphrase:** each workbook's script can require a secret word (set in its Script Properties, never in the code), which the app sends with every entry from Settings. A leaked Web App URL alone is then not enough to add rows. Until a workbook has one, entries are still accepted and the success message warns about it.
- **Chronological logging:** entries are inserted into the correct date position in the sheet, not just appended, so logging a forgotten or backdated expense doesn't break the order.

## Architecture

```mermaid
flowchart TD
    A["Phone: photo / voice / typed text"] --> B["Google Gemini API<br/>extracts structured data"]
    B --> C["Preview screen<br/>edit before logging"]
    C -->|"entry dated 2026"| D["Apps Script Web App<br/>in 2026 workbook"]
    C -->|"entry dated 2027"| D2["Apps Script Web App<br/>in 2027 workbook"]
    D --> E["2026 Google Sheet<br/>monthly tabs, chronological rows"]
    D2 --> E2["2027 Google Sheet"]
    D --> F["Google Drive<br/>Expense Receipts/2026"]
    D2 --> F2["Google Drive<br/>Expense Receipts/2027"]
```

- **`index.html`** (this repo): the entire app, a single-file PWA. Hosted on GitHub Pages and installed to the phone's home screen via Chrome. No build step.
- **Apps Script backend** ([`apps-script/Code.gs`](apps-script/Code.gs)): the version-controlled copy of the script that runs inside each yearly workbook (Extensions → Apps Script). It checks the date and year, checks for duplicates, inserts the entry in date order in the right monthly tab, saves the Raw Input into column G, reads the row back, and replies to the app. The workbook's year is read from its file name (e.g. `2027 Monthly Expenses`), so every year's copy runs the same code. **After changing it here, paste it into the Apps Script editor and redeploy; the repo copy doesn't deploy itself.**
- **Google Sheets**: one formula-driven workbook per year (`2026 Monthly Expenses`, …). Not version-controlled here; they're the user's own spreadsheets.

## Setup

1. **Google Sheet**: have your expense-tracking Sheet ready (12 monthly tabs, headers on row 39, entries starting row 41, columns B:F = Date/Amount/Description/Category/Method).
2. **Apps Script backend**: open the Sheet → Extensions → Apps Script, replace all code with [`apps-script/Code.gs`](apps-script/Code.gs), and deploy it as a Web App (Execute as: Me, Access: Anyone). Run the one-time `addRawInputHeaders()` function once to add the "Raw Input" header to every monthly tab. To update an existing deployment, use Deploy → Manage deployments → pencil → Version: New version → Deploy (the URL stays the same).
3. **Passphrase** (backend version 4 or later): in the Apps Script editor, Project Settings (gear icon) → Script Properties → Add script property → Property `PASSPHRASE`, Value: your secret word → Save script properties. No redeploy is needed. Use the same word in every yearly workbook. Opening the Web App URL in a browser shows `"passphrase":"required"` once it is set.
4. **Gemini API key**: get a free key at [aistudio.google.com/apikey](https://aistudio.google.com/apikey).
5. **Open the app**: visit this repo's GitHub Pages URL in Chrome on Android, open Settings, and enter your Gemini API key, the **Web App passphrase**, and, under **Yearly workbooks**, each year's Apps Script Web App URL. They are stored only in the phone's browser (`localStorage`), never in this repo.

### Starting a new year

Because months run from the 22nd, the new year's workbook is needed from **22 December**.

1. In Google Drive, make a copy of last year's workbook (right-click → Make a copy) and rename it with the new year, e.g. `2027 Monthly Expenses`. The copy includes its Apps Script code.
2. In the copy: Extensions → Apps Script → run `previewPrepareNewYear`, check the log, then run `prepareNewYear`. It clears last year's entries (keeping all formulas), renames "2026 at a Glance" to "2027 at a Glance", and lists any cells that still mention last year. It refuses to run on a workbook that already has entries in its own year. It also clears last year's income figures and links the Opening balance to last year's `ClosingBalance` (IMPORTRANGE): open the "at a Glance" tab, tap cell C36 and tap **Allow access** once.
3. Deploy the copy's script as a new Web App (Deploy → New deployment → Web app, Execute as: Me, Access: Anyone) and authorise it. Open the new URL in a browser: it should show the new year and `"passphrase":"required"`. If it says `"not set"`, add `PASSPHRASE` in the copy's Script Properties (Setup step 3).
4. In the app: Settings → Yearly workbooks → **+ Add a year**, enter the year and the new URL, Save. Keep last year's entry so late entries still reach it.
5. **Add to home screen**: use Chrome's menu → "Add to Home screen" for one-tap access.

## Usage

Tap **Take a photo**, **Attach screenshot**, **Voice note**, or type into the text box and tap **Extract and preview**. Review the AI-extracted fields on the preview screen, correct anything, pick Cash/Visa, and tap **Log this expense**. It's written into the matching monthly tab in the right date position.

## Categories

Categories are hardcoded to match this project's own Masterlist tab (Baby!, Coffee Home, Coffee Out, Communications, Debt, Dry Cleaning, Education, Entertainment, Food Dining Out, Food Take-Out/Snack, Food Work, Gifts, Groceries, Health/medical, Home, Personal, Transportation, Travel, Utilities, Water, zOther). To add a category in the app, add it to the `CATEGORIES` array and to `CATEGORY_HINTS` in `index.html`; the dropdown and the Settings list are generated from the array. The Sheet must be updated too.

How the Sheet uses the list: the `Masterlist` tab holds the categories in `A3:A25` (23 slots). Each monthly tab shows them in `B12:B34` by position (`=Masterlist!A3` …) and totals each one with SUMIF on that name; the "at a Glance" tab reads the same rows. So a category is added to the Sheet by adding it to the Masterlist, with no rows inserted anywhere.

**Education** is added to the Sheet with the one-time script [`apps-script/WorkbookUpdates.gs`](apps-script/WorkbookUpdates.gs): back up the Sheet, run `previewWorkbookUpdates` (changes nothing, logs the plan and a list of data problems), then `applyWorkbookUpdates`. It also fixes the "at a Glance" Year Total, which left out January and February, and adds an Income row, Savings = Income - Expenses, a running Balance, an Opening balance cell (`StartingBalance`, type your 1 January 2026 balance there) and a closing balance (`ClosingBalance`). **Run it before releasing the app version that offers Education**, otherwise Education entries won't appear in the category totals.

## Known limitations

- **Partial security headers on GitHub Pages.** Only the Content-Security-Policy survives (via a `<meta>` tag); `X-Frame-Options`, `Referrer-Policy`, and `Permissions-Policy` aren't settable on GitHub Pages and are not currently applied.
- **Settings don't sync or back up.** The Gemini API key and workbook URLs live only in the phone's browser storage. Clearing browsing data, switching phones, or reinstalling requires re-entering them in Settings.
- **The Gemini models may need updating over time.** Defaults are `DEFAULT_MODELS` in `index.html` and can be overridden in Settings without a code change. Retired models are skipped automatically, but if every model fails, check Google AI Studio's current free-tier model list.
- **"Sent, but not confirmed".** Shown when the script's reply can't be read (timeout or connection drop after sending). The entry was most likely saved; check the sheet before logging it again. The duplicate check will also catch a repeat.
- **Duplicate check is date + amount.** Two genuinely different purchases with the same amount on the same day (e.g. two identical taxi rides) trigger the warning; tap "Log anyway".
- **The month rule lives in two places.** `CYCLE_START_DAY` and `CYCLE_FROM` are set in both `index.html` and `apps-script/Code.gs`. The backend rejects any entry whose month belongs to another year, so a mismatch shows up as an error rather than a wrong row.
- **Script changes are manual per workbook.** Each yearly workbook has its own copy of `Code.gs`; an update has to be pasted and redeployed in each one that is still in use (normally the current and previous year).
- **Not an installable PWA yet.** There's no `manifest.json` or service worker, so it works as a browser home-screen shortcut rather than a fully installable app (no offline caching, no custom install prompt). Deferred until the app grows enough to justify it.
- **The Web App is open to anyone with its URL, unless a passphrase is set.** "Access: Anyone" has no Google login. The passphrase blocks writes from anyone who only has the URL; the health check (opening the URL) still shows the file name and tab names. Wrong-passphrase attempts are noted in the Errors tab at most once an hour, without their content.
- **Public repo.** Required for free GitHub Pages hosting. No secrets live in the code; the API key and Apps Script URLs are only ever in the phone's local browser storage. Never commit a downloaded copy of a workbook.

## Tests

No Google account or phone needed; nothing is sent anywhere.

- `node tests/backend.test.js apps-script/Code.gs`: runs the backend with simulated Google services (passphrase, logging, year check).
- `node tests/app.test.js index.html`: opens the app in headless Chromium (Playwright) with the Apps Script replies faked (Settings, passphrase dialog, retry).

They cannot check the real Apps Script runtime, GitHub Pages, or the phone's camera and microphone.

## Not yet built

- **Split-bill entries**: logging one purchase as multiple rows across different categories from a single voice/text/photo input. Discussed but not started; open design question is whether split amounts are stated explicitly or divided manually on the preview screen.
