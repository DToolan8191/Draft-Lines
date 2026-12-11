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

## Roles (Users tab)

- `manager`: approves or declines cleaning requests and can do everything.
- `tech_rep`: logs services and marks approved cleanings done.
- `sales_rep`: requests cleanings and keeps account details and lines current.

Set `active` to `no` to hide someone from the name list.
