# Expense Tracker

A free, private, single-user expense-tracking Progressive Web App, installed on an Android phone's home screen. Log expenses by photo (receipt), voice note, or typed text; Google Gemini extracts the structured data, and a Google Apps Script backend writes it into an existing, formula-driven Google Sheet. No backend server, no third-party SaaS in the data path, no ongoing cost.

## Features

- **Three ways to log an expense:** take a photo of a receipt, attach a screenshot/gallery image, record a voice note (English or Arabic), or type it directly.
- **AI extraction with model fallback:** Google Gemini (free tier) reads the input and returns date, amount, description, category, and payment method. `gemini-2.5-flash` is always tried first (with one quick retry if busy); other free models are used only if it is busy, out of free quota or unavailable. The model list is editable in Settings.
- **Exact quoted descriptions:** text typed inside quotation marks (`"..."`, `“...”`, `«...»`) becomes the description exactly as written, instead of the AI's wording.
- **Photo editing before reading:** rotate, crop, and hide confidential areas (solid black box or marker) before a photo is sent to the AI or saved to Drive.
- **Date checks:** entries dated in the future, outside the current year, or on an impossible date (e.g. 31/02) are rejected with an explanation.
- **Duplicate warning:** if an entry with the same date and amount already exists in the sheet, the app asks before logging it.
- **Result that stays on screen:** the success or failure message stays until you tap OK, and only says "Logged successfully" after the sheet confirms the row is there.
- **Edit before logging:** every entry lands on a preview screen where all fields can be corrected before it's saved.
- **Raw Input trail:** the original receipt photo (as a Drive link) or the exact wording you typed/said is saved alongside every entry, so you can always check what the AI extracted it from.
- **Chronological logging:** entries are inserted into the correct date position in the sheet, not just appended, so logging a forgotten or backdated expense doesn't break the order.

## Architecture

```mermaid
flowchart TD
    A["Phone: photo / voice / typed text"] --> B["Google Gemini API<br/>extracts structured data"]
    B --> C["Preview screen<br/>edit before logging"]
    C --> D["Google Apps Script Web App"]
    D --> E["Google Sheet<br/>monthly tabs, chronological rows"]
    D --> F["Google Drive<br/>receipt photos"]
```

- **`index.html`** (this repo): the entire app, a single-file PWA. Hosted on GitHub Pages and installed to the phone's home screen via Chrome. No build step.
- **Apps Script backend** (not in this repo, lives in the linked Google Sheet's own Apps Script project): routes each entry to the correct monthly sheet tab by date, inserts it in chronological order, and saves the Raw Input (Drive link or exact wording) into column G.
- **Google Sheet**: the existing formula-driven monthly expense template. Not version-controlled here; it's the user's own spreadsheet.

## Setup

1. **Google Sheet**: have your expense-tracking Sheet ready (12 monthly tabs, headers on row 39, entries starting row 41, columns B:F = Date/Amount/Description/Category/Method).
2. **Apps Script backend**: open the Sheet → Extensions → Apps Script, paste in the backend script, and deploy it as a Web App (Execute as: Me, Access: Anyone). Run the one-time `addRawInputHeaders()` function once to add the "Raw Input" header to every monthly tab.
   - **Confirmation and duplicate check:** add [`apps-script/LoggingConfirmation.gs`](apps-script/LoggingConfirmation.gs) as a second script file, rename the existing `doPost(e)` to `legacyDoPost_(e)`, then redeploy as a new version of the existing deployment (same URL). Instructions are at the top of the file. Without it, the app still logs, but shows "Sent, but not confirmed" and only checks duplicates against entries logged from the same phone.
3. **Gemini API key**: get a free key at [aistudio.google.com/apikey](https://aistudio.google.com/apikey).
4. **Open the app**: visit this repo's GitHub Pages URL in Chrome on Android, open Settings, and enter your Gemini API key and Apps Script Web App URL. Both are stored only in the phone's browser (`localStorage`), never in this repo.
5. **Add to home screen**: use Chrome's menu → "Add to Home screen" for one-tap access.

## Usage

Tap **Take a photo**, **Attach screenshot**, **Voice note**, or type into the text box and tap **Extract and preview**. Review the AI-extracted fields on the preview screen, correct anything, pick Cash/Visa, and tap **Log this expense**. It's written into the matching monthly tab in the right date position.

## Categories

Categories are hardcoded to match this project's own Masterlist tab (Baby!, Coffee Home, Coffee Out, Communications, Debt, Dry Cleaning, Education, Entertainment, Food Dining Out, Food Take-Out/Snack, Food Work, Gifts, Groceries, Health/medical, Home, Personal, Transportation, Travel, Utilities, Water, zOther). To add a category in the app, add it to the `CATEGORIES` array and to `CATEGORY_HINTS` in `index.html`; the dropdown and the Settings list are generated from the array. The Sheet must be updated too.

**Education** was added to the Sheet with the one-time script [`apps-script/AddEducationCategory.gs`](apps-script/AddEducationCategory.gs): back up the Sheet, run `previewEducationCategory` (changes nothing, logs the plan), then `addEducationCategory`. It can be adapted for future categories by changing the constants at the top.

## Known limitations

- **Partial security headers on GitHub Pages.** Only the Content-Security-Policy survives (via a `<meta>` tag); `X-Frame-Options`, `Referrer-Policy`, and `Permissions-Policy` aren't settable on GitHub Pages and are not currently applied.
- **Settings don't sync or back up.** The Gemini API key and Apps Script URL live only in the phone's browser storage. Clearing browsing data, switching phones, or reinstalling requires re-entering them in Settings.
- **The Gemini models may need updating over time.** Defaults are `DEFAULT_MODELS` in `index.html` and can be overridden in Settings without a code change. Retired models are skipped automatically, but if every model fails, check Google AI Studio's current free-tier model list.
- **Write confirmation depends on the updated Apps Script.** The app reads the script's reply to confirm a write. With the older script (no `LoggingConfirmation.gs`), the reply can't be read, so the app shows "Sent, but not confirmed" instead of a false success.
- **Duplicate check is date + amount.** Two genuinely different purchases with the same amount on the same day (e.g. two identical taxi rides) trigger the warning; tap "Log anyway".
- **Only the current year can be logged.** An expense from late December can't be logged after 1 January, because the workbook holds one year.
- **Not an installable PWA yet.** There's no `manifest.json` or service worker, so it works as a browser home-screen shortcut rather than a fully installable app (no offline caching, no custom install prompt). Deferred until the app grows enough to justify it.
- **Public repo.** Required for free GitHub Pages hosting. No secrets live in the code; the API key and Apps Script URL are only ever in the phone's local browser storage.

## Not yet built

- **Split-bill entries**: logging one purchase as multiple rows across different categories from a single voice/text/photo input. Discussed but not started; open design question is whether split amounts are stated explicitly or divided manually on the preview screen.
