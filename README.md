# Daybook

A small personal app for two questions a day: **what did I spend?** and **what did I study?**

Every entry is written to one Excel file you already own, `MyTracker.xlsx` in your **personal OneDrive**. There is no backend, no database and no Microsoft 365 business account. The browser downloads the workbook, changes it with [SheetJS](https://sheetjs.com), and uploads it back to the same OneDrive file. Each upload is guarded by the file's eTag, so a newer version is never overwritten by accident.

- React + TypeScript + Vite + Tailwind CSS
- MSAL (browser) for Microsoft sign-in; Microsoft Graph **DriveItem** endpoints for the file
- SheetJS (Community Edition) to read and write the `.xlsx` in the browser
- Installable PWA (Add to Home Screen on iPhone)

It has exactly two screens, **Expenses** and **Study**. Each entry is stamped with the device's current date and time unless you tap the small date pill on the form to pick an earlier one (handy for something you forgot to log). An entry for another day goes into that day's row, in that month's sheet; the screen keeps showing today.

---

## Quick start

```bash
npm install
cp .env.example .env        # fill in the values below
npm run dev                 # http://localhost:5173 (real Microsoft sign-in)
npm run dev:mock            # no Microsoft account needed (fake sign-in + fake OneDrive file)
```

### Environment variables

| Variable                 | Required | Description                                                                             |
| ------------------------ | -------- | --------------------------------------------------------------------------------------- |
| `VITE_MSAL_CLIENT_ID`    | yes      | Application (client) ID of your Entra app registration                                  |
| `VITE_MSAL_TENANT`       | no       | Defaults to `consumers` (personal Microsoft accounts)                                   |
| `VITE_ONEDRIVE_DRIVE_ID` | no       | ID of your OneDrive (e.g. `DBEAEE3E981CFDB1`). Omit to use `/me/drive`                   |
| `VITE_ONEDRIVE_ITEM_ID`  | no       | DriveItem ID of `MyTracker.xlsx`. Without it, or for any other account, see below        |
| `VITE_MSAL_REDIRECT_URI` | no       | Defaults to the page origin; must exactly match an SPA redirect URI in Entra           |

These values are public: they're compiled into the frontend, and none of them are secrets. `.env` is git-ignored.

**Other accounts and new phones.** When the configured file isn't there or the signed-in account isn't allowed to open it (another person's account gets 403), Daybook uses `MyTracker.xlsx` at the top of that account's own OneDrive, and creates it there, empty, if there isn't one. The address that worked is remembered on the device. The built-in autopays (Jar) are only added to the configured file; subscriptions work in any workbook.

### Finding your drive and item IDs

Sign in to [Graph Explorer](https://developer.microsoft.com/graph/graph-explorer) with the same Microsoft account and run:

```
GET https://graph.microsoft.com/v1.0/me/drive/root:/MyTracker.xlsx
```

(Adjust the path if the file is in a folder, e.g. `/me/drive/root:/Documents/MyTracker.xlsx`.) The response's `id` is the item ID, and `parentReference.driveId` is the drive ID. Personal OneDrive item IDs look like `DBEAEE3E981CFDB1!s4c19…`. If you configure only the part after the `!`, Daybook also tries the full `<driveId>!<id>` form.

### Microsoft Entra app registration

1. <https://entra.microsoft.com> → **App registrations → New registration**.
2. **Supported account types:** *Personal Microsoft accounts only* (or *any org directory + personal accounts*).
3. **Redirect URI:** platform **Single-page application (SPA)**, `http://localhost:5173`. Add your production URL too once deployed.
4. **API permissions → Microsoft Graph → Delegated → `Files.ReadWrite`.** You consent to it the first time you connect.
5. Copy the **Application (client) ID** into `.env`.

No client secret is created or needed. The app is a public client that uses the authorization-code flow with PKCE.

**Staying signed in.** Microsoft caps a single-page app's refresh token at 24 hours, and apps can't raise it. So when you open Daybook after that, it quietly bounces through Microsoft (`prompt=none`) and comes back with fresh tokens, with no screen to tap through, as long as Microsoft still remembers you. Tick **Stay signed in** when you first sign in. If a request fails mid-session because the sign-in ran out, Daybook redirects to Microsoft by itself. You only see the “sign in again” banner once Microsoft itself has signed you out, or when an automatic reconnect was already tried in the last 10 minutes, so it can't loop.

---

## How saving works

```
tap "Add expense"
  → GET  /drives/{driveId}/items/{itemId}            metadata: eTag + short-lived download URL
  → GET  <@microsoft.graph.downloadUrl>              the .xlsx bytes (skipped if eTag unchanged since last read)
  → SheetJS: find this month's sheet (create if missing), find today's row, merge the entry
  → PUT  /drives/{driveId}/items/{itemId}/content    If-Match: <eTag>
        412 Precondition Failed → someone saved first: re-download their version, re-apply, retry (max 3)
```

- **Always from the latest file.** The new totals and JSON are computed from the file as it is in OneDrive at that moment, never from what the screen showed earlier. If the workbook was changed in Excel on another device, the entry is added to that version.
- **Never overwrite a newer version.** Every upload carries `If-Match`. If the file changed since it was downloaded, OneDrive rejects the upload and Daybook starts again from the newer file.
- **No duplicates on retry.** Each entry has a client-generated `id`, which is kept with the draft in `sessionStorage` until the save succeeds. An upload can reach OneDrive even when the response never makes it back (a timeout or a dropped connection). In that case the retry finds the `id` already in the file and doesn't add it again, even after a reload or a sign-in redirect.
- **One save at a time.** Saves are queued and the button is disabled while saving, so double taps do nothing.
- **Nothing lost on failure.** The form keeps what you typed until OneDrive confirms the save. Errors say plainly that the entry was not saved.
- **Reads are cheap.** Opening the app makes one metadata request. The file is downloaded only when its eTag changed, and both tabs share that one download.

### Workbook structure

One sheet pair per month, created automatically the first time you save in that month: `Sep 2026 - Expenses`, `Sep 2026 - Study`, then `Oct 2026 - …`, and so on. The month comes from the device's local date, so months and years roll over on their own (Dec 31 → Jan 1 goes to `Jan 2027 - …`). Month sheets are kept newest first (`Oct 2026 - Expenses`, `Oct 2026 - Study`, `Sep 2026 - …`), so the current month is the first tab; other sheets, including ones Daybook didn't create, follow in their own order and their contents are left alone.

**Expenses:** one row per day. Columns are found by their header, so a sheet from before a category existed still reads correctly; the first time Daybook writes to it, the missing column is inserted where it belongs (moving the cells to its right along, column widths included), or added after the last column if the sheet has formulas or merged cells.

| Date       | Food | Vehicle | Savings | Quick Commerce | Shopping | Travelling | Utilities | Subscriptions | Health | Casual | Other | Total | Details |
| ---------- | ---- | ------- | ------- | -------------- | -------- | ---------- | --------- | ------------- | ------ | ------ | ----- | ----- | ------- |
| 30/09/2026 | 550  | 500     | 0       | 420            | 1200     | 0          | 0         | 0             | 0      | 0      | 100   | 2770  | `[…]`   |

`Details` is a JSON array: `[{ "id": "…", "item": "McDonald's", "amount": 200, "category": "Food", "payment": "UPI", "upiApp": "GPay", "time": "14:20" }, …]`

`payment` is one of `Credit Card`, `Debit Card`, `UPI`, `Cash` (entries saved earlier may say `Mastercard Credit Card` or `RuPay Credit Card`, and are shown as saved). `upiApp` (BHIM, GPay, MobiKwik, Amazon Pay, Navi, Paytm, WhatsApp, Others) is only present for UPI. Entries saved before payment methods existed simply have no `payment`.

**Split expenses.** An expense paid for others too ("Split with others" in the form, names added one by one) is split equally, you included, or, with **Split equally** unticked, by the amount typed for each person (yours is whatever is left unless you type it; the shares must add up to the amount). Its entry keeps `fullAmount` (what you paid) and `split`: `[{ "name": "Manoj", "share": 1000, "repaid": true, "repaidOn": "12/10/2026" }, …]` (the others' shares; yours is the rest). `amount`, and so the category and `Total`, is `fullAmount` minus the shares paid back. **Owed to you** on the Expenses tab lists every split with someone still to pay you back, from any day; ticking a person marks their share repaid, records the day (`repaidOn`, shown next to their name) and takes it off that day's spending (unticking puts it back and clears the day).

**Daily autopay.** `src/services/autopay.ts` lists fixed daily payments (currently Jar: ₹70 a day to Savings via UPI · GPay, from 01/10/2026). Whenever the Expenses tab loads, any day since `firstDay` that doesn't have the entry yet gets it, including days the app wasn't opened, in one upload. Each has the id `autopay:<key>:<dd/mm/yyyy>` and `"auto": true`, so it's never added twice (even from two devices), and a day that already has a matching entry typed by hand is skipped. Edit that list to change the amount or stop it.

**Deleting.** Each of today's entries has a bin button (tap it, then tap **Delete** to confirm). Deleting takes the amount off its category and `Total` (or the minutes off `Total Duration`) and removes the entry from the JSON, using the same If-Match protection as saving. A deleted autopay leaves `{ "id": "autopay:…", "removed": true }` in `Details` so it isn't added back.

**Income:** a sheet of extra income (freelance payments and the like), added from **Extra income** on the Expenses tab: `ID`, `Date` (dd/mm/yyyy text), `From`, `Amount`, `Received via` (UPI, Bank transfer, Cash, Other), `Deducted`, `Kept`, `Deductions`. Part of a payment passed on to someone (**Deduct**, when adding it or later) is listed in `Deductions` as JSON (`[{ "id", "to", "amount", "day" }]`); only `Kept` (Amount minus Deducted) counts as income, and a deduction isn't spending either. It never changes the Expenses sheets; the Summary shows what was kept per month or year, by who paid, with what was received and passed on.

**Balance:** a sheet of what each month starts with (as you type it), one row per month: `Month` ("Dec 2026"), `Salary`, `Carried over` (what was in the bank before the salary), `Starting balance` (the two added up) and `Recorded on`. On the last day of a month (30th, 31st, or 28th/29th in February) the Expenses tab shows a **Salary credited?** tick; ticking it opens a form for your bank balance plus salary, saved as the next month's starting balance. If you miss that day, it asks for the current month's instead. It's only what you type: nothing is worked out from logged spending. Tap the pencil to change it. The Summary's **Money in …** card adds that month's extra income to it (what you *had*), shows what you logged as spent (savings included) and what's left. While the month is running, *can spend* is had minus logged spending, with a rough per-day figure. Once next month's balance is typed in, *left* is that bank balance, and the gap (the ₹5–10 things nobody logs) shows as *not logged*. The year view does this month by month.

**Subscriptions:** a sheet listing monthly subscriptions (managed from the Expenses tab, editable in Excel): `ID`, `Name`, `Amount`, `Day` (1–31; past the end of a short month means its last day), `Payment`, `UPI app`, `Starts`. Each is added to that day's Expenses row as a `Subscriptions` entry (`"auto": true`, id `autopay:sub-<ID>:<date>`), catching up on days the app wasn't opened, unless the same name and amount was already entered by hand that day. Deleting a charge leaves a `{ "id", "removed": true }` marker so it isn't added back; removing a subscription stops future charges and keeps past ones.

Editing an entry replaces it in one upload: it comes out of its day (amounts and Details) and the new version goes to the day it now belongs to.

**Study:** one row per day.

| Date       | Total Duration | Topics |
| ---------- | -------------- | ------ |
| 30/09/2026 | 195            | `[…]`  |

`Total Duration` is in minutes. `Topics`: `[{ "id": "…", "topic": "React", "duration": 90, "time": "10:00" }, …]`

### Editing the workbook in Excel

You can edit the workbook directly; Daybook works from whatever is there:

- A new expense **adds to** the current value of its category cell. `Total` is then set to the sum of the category cells. Other cells in the row are not written.
- A new study session adds to the current `Total Duration`.
- JSON entries are only ever appended. Existing ones, including ones with extra or missing fields, are kept as they are.
- Daybook **refuses to save** rather than guess when a cell it has to change doesn't make sense: invalid JSON in `Details`/`Topics`, JSON that isn't a list, or text in an amount cell. It tells you which cell to fix and keeps your entry in the form.
- Dates are written as text (`dd/mm/yyyy`). If Excel converts one to a real date, Daybook still recognises it.
- If the configured file isn't a real `.xlsx`, it's refused instead of being converted and overwritten.

### What SheetJS keeps, and what it doesn't

Saving rewrites the whole `.xlsx` file. The free Community Edition of SheetJS keeps cell values, formulas, sheets, merged cells, column widths and number formats. **It does not keep** cell styling (fonts, fills, borders), charts, images, pivot tables, conditional formatting or data validation. Keep `MyTracker.xlsx` as a plain data workbook. OneDrive's **Version history** lets you restore any earlier version.

Formulas are kept, but their cached results aren't recalculated until Excel opens the file.

---

## Development

```bash
npm run dev          # real sign-in (needs .env)
npm run dev:mock     # fake sign-in + in-browser fake OneDrive file, persisted in localStorage
npm test             # unit tests (Vitest)
npm run test:e2e     # browser tests (Playwright; starts the mock server itself)
npm run lint
npm run typecheck
npm run build        # type-check + production build into dist/
npm run preview      # serve the production build (service worker active)
npm run icons        # re-render the PWA icons from scripts/generate-icons.mjs
```

**Mock mode** replaces Microsoft with `src/dev/fakeGraph.ts`. That's a fake of the DriveItem endpoints, with real eTags, `412` on a stale `If-Match`, and a pre-authenticated download URL. From the browser console, `__daybookFake` lets you simulate things:

- `__daybookFake.failNext(0)`: a network failure
- `__daybookFake.failNext(401)`: an expired session
- `__daybookFake.failNext(423)`: a locked file
- `__daybookFake.loseNextWriteResponse()`: the upload lands but the response is lost
- `__daybookFake.sheets()`: see the file's contents
- `__daybookFake.setSheets(…)`: "save from Excel on another device"

None of the mock code is included in production builds.

**Browser tests** (`e2e/`) run at 320px, iPhone 15 and desktop sizes. They cover:

- The full expense and study flows, verified against the decoded `.xlsx`
- Validation, and saving/success states
- Closing and reopening the app
- Network failure, a lost response, and session expiry with the draft restored
- Changes saved in Excel elsewhere
- A missing file and invalid JSON
- Sep 30 → Oct 1 and Dec 31 → Jan 1 rollovers (using a fake clock)
- The header menu
- Layout: no horizontal scroll; nothing hidden behind the tab bar; the tab bar tucks away while typing on touch devices
- Keyboard use, and axe accessibility checks
- The PWA assets

Chromium's mobile emulation stands in for Safari. It's not a substitute for trying the app on a real iPhone.

---

## Install on iPhone (PWA)

1. Deploy the site over HTTPS (below) and open it in **Safari**.
2. Share → **Add to Home Screen** → Add.
3. Launch Daybook from the Home Screen: it opens full-screen, with its own icon and name. Sign in once. The Home Screen app keeps its own sign-in, separate from Safari's.

The service worker caches the app shell and fonts so the app opens instantly. It **never** caches Microsoft sign-in or Graph requests, so your data is always read live from OneDrive. Saving needs a connection; there is no offline queue.

## Deployment

It's a static site. Build it and host `dist/` on any static HTTPS host: Azure Static Web Apps, Netlify, Vercel, Cloudflare Pages or GitHub Pages.

1. Set `VITE_MSAL_CLIENT_ID`, `VITE_ONEDRIVE_DRIVE_ID` and `VITE_ONEDRIVE_ITEM_ID` as build-time environment variables.
2. `npm run build`, then publish `dist/`.
3. Add the deployed origin as an **SPA** redirect URI in the Entra app registration.
4. Serve `sw.js` without long-lived caching (most hosts do by default), so updates reach installed apps.

---

## Daily 11 PM reminder: status and limitation

**Daybook can't send a scheduled 11 PM notification.** No frontend-only mechanism does this reliably on iOS:

- iOS 16.4+ supports Web Push for Home Screen apps, but a push must come from a **server**, and a frontend-only app has none.
- There's no web API for scheduling a local notification. The proposed Notification Triggers API was abandoned, and Safari doesn't implement it.
- Periodic Background Sync isn't supported in Safari, and a service worker can't run on a timer.

**What Daybook does instead:** in the header menu (tap **Connected**), **Add 11 PM reminder to Calendar** opens a small calendar file (`public/daybook-reminder.ics`). It's a daily 11 PM event, "Log today's expenses and study", with an alert. Your phone's Calendar app then does the reminding, which is reliable and needs no server.

An alternative on iPhone: in the Shortcuts app, create a Personal Automation for **Time of Day 23:00 → Show Notification** (or **Open URL** with your Daybook address).

---

## Architecture

```
src/
  main.tsx                 picks real (MSAL) or mock auth; registers the service worker (production)
  App.tsx                  connect gate, header + menu, session-expired banner, tab bar
  components/
    ConnectScreen.tsx
    ExpensesView.tsx       today's total, month total, form, today's entries
    StudyView.tsx
    Logo.tsx               the Daybook mark
    ui.tsx                 small shared pieces (animated number, submit button, notes, empty state)
  hooks/
    useDayData.ts          load today's snapshot; reload on day change / return to foreground
    useSubmit.ts           single-flight saves and plain-language error messages
    useDraft.ts            form drafts (incl. the entry id) in sessionStorage
    useToday.ts            current local day, re-checked every 30s
  services/
    auth.ts                MSAL: sign in/out, silent token, reconnect (Files.ReadWrite)
    graphClient.ts         fetch wrapper: auth header, timeouts, retries for 429/5xx, typed errors
    config.ts              which OneDrive file (from .env)
    driveFile.ts           DriveItem metadata, download, If-Match upload
    workbook.ts            SheetJS workbook: read/ensure sheet/write row; eTag-guarded transactions
    sheets.ts              row/sheet shapes and helpers
    cells.ts               safe parsing of number and JSON cells
    expenses.ts            expense row format and merge logic
    study.ts               study row format and merge logic
  lib/                     dates & sheet names, rupee and duration parsing, pointer detection
  dev/                     fake OneDrive + mock auth + xlsx fixtures (development/tests only)
e2e/                       Playwright browser tests
public/                    manifest, service worker, icons, reminder .ics
```

The UI only calls `loadExpenses/addExpense` and `loadStudy/addSession`. Swapping the storage target means changing `driveFile.ts`/`workbook.ts` and nothing above them.

## Known limitations

- **Styling loss on save.** See "What SheetJS keeps" above. OneDrive's version history is the safety net.
- **The whole file is uploaded on every save.** That's fine for a personal workbook (tens of KB). A very large workbook would make saves slower.
- **Locked file.** If OneDrive reports the file locked (`423`), the save is refused with a message; close it in Excel and retry. Plain co-authoring usually doesn't lock the file, but a save racing an Excel autosave can conflict. Daybook then retries from the newer version up to three times.
- **Online only.** There's no offline queue. Entries stay in the form until they're saved.
- **No editing or deleting entries in the app.** Do that in Excel: adjust the category/total cells and the JSON together.
- **Only today is shown**, plus the month's expense total. The history lives in the workbook.
- **The device clock decides the day.** Entries made while travelling follow the phone's time zone.
- **No push reminders** (see above).
