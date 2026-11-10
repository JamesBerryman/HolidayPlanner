# Office Holiday Planner - setup

1. Create a new Google Sheet (e.g. "Office Holiday Planner").
2. Extensions > Apps Script.
3. Replace everything in Code.gs with the contents of Code.gs.
4. Click + next to Files > HTML, name it Index (exactly), paste Index.html.
5. Save. In the function dropdown choose setupSheet, click Run, and allow the permissions.
6. Back in the Sheet, open the People tab and type each person's "Allowance hours".
7. Apps Script > Deploy > New deployment > type Web app.
   Execute as: Me. Who has access: Anyone within your organisation (or "Anyone with Google account").
   Deploy, then open the Web app URL. Bookmark it on both phones/PCs.
   After code changes: Deploy > Manage deployments > edit > New version.

Tabs
- Settings: holiday year dates, hours per full day (8, or 7.5 if there's an unpaid break), exam season (mm-dd).
- People: code, name, colour, allowance hours.
- Key Dates: Bank holiday / School holiday / Christmas closure rows. Add next year's rows when the council publishes them.
- Bookings: filled in by the page. Don't edit the ID column.
