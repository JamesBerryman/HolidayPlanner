# Office Holiday Planner

A small holiday calendar for two people who share an office: **James B** (JB, blue) and **James W** (JW, red). It runs as a Google Apps Script web app, and the bookings are stored in a Google Sheet.

The page opens on a year view for the holiday year (September to August by default). It is laid out like the Isle of Wight term-dates poster: each month is a block, the weekdays run down the left, and the weeks run across. There is also a normal month view if you want it.

![Year view on a desktop](docs/screenshots/year-view-desktop.png)

![Year view on a phone](docs/screenshots/year-view-mobile.png)

## How holiday is counted

Work is 8am to 4pm, Monday to Friday.

- A full day uses **Hours per full day** from the Settings tab. A new sheet starts at **7.4** (8am to 4pm, minus lunch, 37 hours a week). A morning or an afternoon is half of that, so 3.7 hours. Booked hours follow that setting even for days you booked earlier. The Hours column on Bookings is updated to match when you open the page. Totals are rounded, so you see 3.7h and 14.8h rather than a long trail of digits. If your sheet already has a number in Hours per full day, that number is left as it is.
- Each person's allowance for the year is **Allowance hours** on the People tab. It changes every year, so you type it in. The cards at the top show hours booked, hours left, and the same amounts in days.
- You cannot both be off at the same time, because someone has to be in. One of you taking the morning and the other the afternoon on the same day is fine.
- If someone has approved you both being off, the form names who is already away and on which days. Tick **Both off approved** and write who approved it in the note. You still cannot book over your own holiday. Those days are ringed on the calendar and the note shows in Upcoming holiday.
- Weekends, bank holidays and the Christmas closure are skipped when you book a range. They do not use extra hours, and they are not a clash.
- School holidays (half terms, Easter and summer) are shown in green. You can still book them. The dates are the Isle of Wight 2026/27 term dates, stored on the Key Dates tab so you can add next year yourself.
- Exam season (May and June, set on Settings) is blocked unless you tick **Agreed exception** and write a note saying who agreed it.

## Christmas closure

The office is shut from **21 December 2026 to 1 January 2027**. That covers the weeks starting 21 December and 28 December. Everyone is back on **Monday 4 January 2027**. Saturday 2 January and Sunday 3 January are ordinary weekends after the closure ends on the Friday.

Those days are blocked. You cannot book them, and it is expected that you are both off, so the usual "someone must be in" rule does not apply. The calendar shows both colours on those days, on the year view and the month view.

The hours are **not** taken off day by day. Each of you gives up **2 days** of your own allowance (14.8 hours when a full day is 7.4). The employer covers the rest of the shutdown, including 3 free days. The 2 days come off once for the holiday year, for each person, whenever a Christmas closure falls inside that year. The card shows:

`Christmas closure: 14.8h (2 days)`

That amount is included in **Booked**. It is not a row in the bookings list, and you cannot cancel it here. Change **Christmas closure days deducted** on the Settings tab if the number of days should be different. Set it to 0 if nobody should lose any allowance.

## Set up the Google Sheet (copy and paste)

You do not need any extra tools for this.

1. Create a new Google Sheet, for example "Office Holiday Planner".
2. **Extensions > Apps Script**.
3. Replace everything in `Code.gs` with the contents of `Code.gs` from this project.
4. Click **+** next to Files, choose **HTML**, and name the file `Index` (exactly that, no `.html`). Paste in `Index.html`.
5. Save. In the function dropdown choose `setupSheet`, click **Run**, and allow the permissions.
6. Back in the Sheet, open the **People** tab and type each person's **Allowance hours**.
7. On **Settings**, check the dates and **Christmas closure days deducted** (it starts at 2).
8. **Deploy > New deployment**. Click the gear and choose **Web app**.
   - Execute as: **Me**
   - Who has access: **Anyone within your organisation**, or **Anyone with a Google account** if you are on a personal Gmail account and want both of you to open it.
9. Click **Deploy**, allow access, and copy the web app URL. Bookmark it on both phones and computers.

`appsscript.json` in this project sets the clock to **Europe/London** and the runtime to **V8**. If you are pasting by hand, open the Apps Script **Project settings** and set the time zone to Europe/London as well.

### Tabs

| Tab | What it is |
| --- | --- |
| Settings | Holiday year start and end, hours per full day, exam season (`mm-dd`), Christmas closure days deducted |
| People | Code, name, colour, allowance hours |
| Key Dates | Bank holiday, School holiday, or Christmas closure. One row per range. |
| Bookings | Filled in by the page. Don't edit the ID column. The closure deduction is not stored here. **Clash override** and **Group ID** are added on the end of this tab automatically when you open the page. |

### Update the live page after you change the code

Saving in the editor is not enough for the shared link. Copy the new `Code.gs` and `Index.html` over the old files (the HTML file in Apps Script is still named Index). You do not need to edit the Sheet, and you do not need to run setupSheet again. The next time the page loads it adds any missing **Clash override** and **Group ID** columns on the end of Bookings. A blank Group ID is filled in for you: consecutive working days for the same person, with the same part and note, become one booking. Your Hours per full day cell is not changed.

1. **Deploy > Manage deployments**.
2. Click the pencil on the web app.
3. Version: **New version**.
4. Click **Deploy**.

The URL stays the same. Phones that already have the bookmark pick up the new version.

If your Sheet was created before the Christmas closure setting existed, run `setupSheet` again. It will not wipe your tabs or your allowances. It only adds settings that are missing.

## Use the page

The **Year** view is the default. **Month** switches to one month at a time. On a phone the months stack in one column. On a wider screen they sit in two or three columns.

**Print year** (or Ctrl/Cmd+P while the page is focused) prints the year. Portrait A4 is the default, with the months in three columns and four rows, the same shape as the year on screen. Landscape is the other choice beside the button. The Google page wraps this app in a frame, and printing from inside that frame does not show the calendar, so the button opens a new browser tab and prints from there. Allow pop-ups if the browser asks. The printout has the title, the holiday-year dates, a short line of booked and remaining hours for each person, the legend, and the twelve months. Buttons, the booking form and the upcoming list stay off the paper unless you tick **Include upcoming list**. Colours are kept. A month is not split across two pages.

While the Sheet is loading you see "Loading holidays…". Saving or cancelling shows a short bar at the top and the buttons wait until that finishes.

Tap a working day to book it. You can set an end date to book a range. Weekends and blocked days inside the range are skipped. Half days show as a split cell: left is the morning, right is the afternoon.

Upcoming holiday shows one row per booking, for example `James B · Mon 15 Feb – Fri 19 Feb 2027 · 5 days (37h)`. **Cancel this booking** removes only that block, after asking you to confirm the days and hours. It does not cancel anyone else's holiday, and it does not cancel your other bookings. **Cancel dates** removes just your booked days between two dates, so you can drop the second week of a two-week booking and leave the first week. Open a day on the calendar to cancel that single day.

"Booking as" is remembered in the browser. It is not a Google login. Anyone with the link can book as either person.

## Optional: push the code with clasp

[clasp](https://github.com/google/clasp) uploads the files for you. You can ignore this and keep using copy and paste.

The script has to be the one that **belongs to the Sheet** (the one you open with Extensions > Apps Script). A standalone script will not see the Sheet.

1. Install Node, then `npm install -g @google/clasp`.
2. `clasp login`.
3. Create the Sheet and run `setupSheet` once, using the steps above, so the script is tied to that Sheet.
4. In Apps Script, open **Project settings** and copy the **Script ID**.
5. Copy `.clasp.json.example` to `.clasp.json` and paste the ID into `scriptId`. Leave it empty in the example file. Do not commit your real `.clasp.json`.
6. From this folder, run `clasp push`.

`.claspignore` stops the tests, the README and `node_modules` from being uploaded. `appsscript.json` sets the V8 runtime and the Europe/London time zone. Its web app access is `DOMAIN` (people in your organisation). If you use a personal Gmail account, choose **Anyone with a Google account** on the deploy screen instead.

`clasp push` updates the saved code. The shared link still needs a new deployment version, as above. You can do that in the browser, or with `clasp deploy` if you are comfortable with the command line.

## Run the tests

The booking rules and the year-view dates are tested with Node. Apps Script cannot run on a normal computer, so the tests use small stand-ins for `SpreadsheetApp`, `Utilities`, `Session` and `LockService`.

```bash
npm test
```

You need Node 18 or newer. There are no packages to install for the tests. They cover the 7.4 hour day, clashes (including an approved both-off day), half days shared on one day, bank holidays, the Christmas closure, the exam exception, the allowance limit, grouping a range into one booking, cancelling part of that range, an older Bookings tab, and the shape of the year grid.

`node preview/render.js` saves the screenshots. That needs Chrome and `puppeteer-core` (`npm install puppeteer-core`). You do not need it to run the tests.

## Files

| File | What it is |
| --- | --- |
| `Code.gs` | Server side: the Sheet, the rules, and the year-view dates |
| `Index.html` | The page |
| `appsscript.json` | Time zone and runtime for clasp |
| `test/` | The Node tests |
| `preview/render.js` | Screenshot script |
