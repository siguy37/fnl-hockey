# FNL Roller Hockey

Website for the Friday Night roller hockey league.

- `index.html`: public schedule and sign-up. With a personal link (`?p=CODE`), families mark each Friday In or Out and see that week's teams.
- `admin.html`: organizer page (PIN): availability grid, team builder, roster with skill ratings and personal links, reminders.
- `apps-script/Code.gs`: goes in the "FNL Roller hockey 2027" Google Sheet (Extensions → Apps Script). It reads and writes the sheet and sends the Monday/Wednesday reminder emails.
- `config.js`: the Apps Script web app URL.

No player contact info is stored in this repo. It all stays in the Google Sheet.
