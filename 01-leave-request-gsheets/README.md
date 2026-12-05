# Leave Request Automation in Google Sheets (demo)

Google Form plus Apps Script that turns a spreadsheet into a lightweight leave management system.

## What it does
- Counts working days automatically (Monday to Friday, excluding the dates in the Holidays sheet)
- Managers approve or reject with a dropdown in the Status column
- Employees receive an email when their request is decided
- Annual leave balance updates on approval, and a request that exceeds the balance is rejected automatically
- Monthly summary by leave type, plus an "HR Tools" menu

## Setup (about 10 minutes)
1. Create a Google Form with Email, Name, Leave Type (include "Annual Leave"), Start Date, End Date, Reason. Link it to a new spreadsheet.
2. Rename the response sheet to `Requests` and make sure the columns follow the order listed at the top of `Code.gs`.
3. Extensions > Apps Script, paste `Code.gs`, save, run `setup`, accept permissions.
4. Fill the Holidays sheet with public holiday dates.

## Notes
- Uses MailApp, which is subject to Google's daily email quota.
- Leave rules (quota 12 days, Monday to Friday) are constants at the top of the script and easy to change.
