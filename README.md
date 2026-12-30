# Team Toolan Draft Lines

A phone-friendly app for draft lines, line cleanings and work orders across Team Toolan's on-premise accounts.

- `index.html` is the whole app. It runs on GitHub Pages and holds no account data.
- `Code.gs` is the Google Apps Script that reads and writes the **Team Toolan Draft Lines** Google Sheet.
- The sheet holds the data: Accounts, Lines, Services, WorkOrders, Users, Cities and Settings.

## How access works

The sheet only answers when the app sends it the team code from the sheet's Settings tab.
Each person enters the code once on their phone, then picks their name from the Users tab.
Picking a name is not a password: anyone with the code can pick any name.
To lock someone out, change the code in Settings and give the new one to the team.

## Setup (once)

1. In the sheet, type a team code in Settings, cell B2 (at least 4 characters).
2. Open Extensions > Apps Script, replace everything there with `Code.gs`, and save.
3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone. Authorize it.
4. Copy the web app URL into `API_URL` near the top of the script in `index.html`.
5. Turn on GitHub Pages for this repository (branch `main`, root folder).
6. For emails, fill in the Settings rows the script adds (`service_email_to`, `request_email_to`, `issue_email_to`, `daily_report_to`, `app_url`) and each person's address in the Users `email` column. To start the 5 PM daily report, run `setupDailyReport` once from the Apps Script editor.

## Draft issues

On any account, **Report draft issue** lets anyone pick what's wrong: needs cleaning, foamy or slow pour, line down, gas or CO2 problem, new line or tap, remove a line, or other, with an optional tap.
Cleanings wait for a manager's approval. Every other issue goes straight to the Open list for draft service.
An account can have one open issue of each type.

## Emails

Sent from the Google account that owns the sheet, only to addresses typed into the sheet:

- A service is logged: `service_email_to`, the rep on the account and the rep who reported the issue.
- A cleaning is requested: `request_email_to`.
- Any other draft issue is reported: `issue_email_to`.
- A cleaning is approved or declined: the rep who asked.
- 5 PM daily report of the day's services: `daily_report_to`.

## Roles (Users tab)

- `manager`: approves or declines cleaning requests and can do everything.
- `tech_rep`: logs services and marks approved cleanings done.
- `sales_rep`: requests cleanings and keeps account details and lines current.

Set `active` to `no` to hide someone from the name list.

## Route notes

A second app, Team Toolan Route Notes, lives in the `route-notes/` folder and is served at `/route-notes/`. It uses its own Google Sheet and team code. See `route-notes/README.md`.

## Fit-in requests

`fit-in/index.html` is the team's fit-in request form, on its own link. It holds no account data. Its sheet and script are separate from Draft Lines: the **Team Toolan Fit-In Requests** Google Sheet. It uses the same team code as route notes. The team home page has a second copy of this form, so change both together.
