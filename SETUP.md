# Office Holiday Planner - setup

The full guide, including the year view, the Christmas closure and clasp, is in [README.md](README.md). Short version:

1. Create a new Google Sheet (e.g. "Office Holiday Planner").
2. Extensions > Apps Script.
3. Replace everything in Code.gs with the contents of Code.gs.
4. Click + next to Files > HTML, name it Index (exactly), paste Index.html.
5. Save. In the function dropdown choose setupSheet, click Run, and allow the permissions.
6. Back in the Sheet, open the People tab and type each person's "Allowance hours".
7. On Settings, check "Christmas closure days deducted". It starts at 2, which is 2 full days off each person's allowance for the shutdown. The employer covers the rest.
8. Apps Script > Deploy > New deployment > type Web app.
   Execute as: Me. Who has access: Anyone within your organisation (or "Anyone with a Google account").
   Deploy, then open the Web app URL. Bookmark it on both phones and computers.

After code changes: Deploy > Manage deployments > pencil > Version > New version > Deploy.
The link stays the same. Saving the script is not enough for that link to update.

If the Sheet was created before the Christmas closure setting existed, run setupSheet again. It will not wipe your tabs. It only adds the missing setting.

Tabs
- Settings: holiday year dates, hours per full day (7.4, which is 8am to 4pm minus lunch), exam season (mm-dd), Christmas closure days deducted.
- People: code, name, colour, allowance hours.
- Key Dates: Bank holiday / School holiday / Christmas closure rows. The closure is 21 Dec 2026 to 1 Jan 2027. Add next year's rows when you know them.
- Bookings: filled in by the page. Don't edit the ID column. The Christmas closure is not stored here. Clash override and Group ID columns are added for you when the page loads. You do not need to insert them yourself.
