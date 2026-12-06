# Leave Request Automation in Google Sheets (demo)

Google Form plus Apps Script that turns a spreadsheet into a lightweight leave management system. Source: [Code.gs](Code.gs)

## What it does
- Counts working days automatically (Monday to Friday, excluding the dates in the Holidays sheet)
- Rejects requests with no working days in the date range and tells the employee why
- Managers approve or reject with a dropdown in the Status column, one row at a time or by pasting into several rows
- Employees receive an email when their request is decided
- Annual leave balance updates on approval, and a request that exceeds the balance is rejected automatically
- Each request is processed exactly once: a decided row cannot be changed by accident, so the balance and the emails always match
- Monthly summary by leave type, plus an "HR Tools" menu

## Setup (about 10 minutes)
1. Create a Google Form with Email, Name, Leave Type (include "Annual Leave" spelled exactly like this), Start Date, End Date, Reason. Turn on "Collect email addresses" or ask for Email as the first question. Link the form to a new spreadsheet.
2. Rename the response sheet to `Requests`. The columns must follow the order listed at the top of `Code.gs`.
3. Extensions > Apps Script, paste `Code.gs`, save. In Project Settings, set the time zone to the spreadsheet's time zone (File > Settings).
4. Run `setup` and accept the permissions. It adds the Working Days, Status, and Processed headers and the other sheets.
5. Fill the Holidays sheet with public holiday dates. Set a quota per employee in the Balance sheet if it is not 12 (0 is allowed).

## Notes
- Uses MailApp, which is subject to Google's daily email quota. If an email fails, the decision is still saved and a message appears in the sheet.
- If two approvals happen at the same moment and one has to wait too long, use HR Tools > Process decided requests.
- To reverse a decision that was already emailed, adjust the Balance sheet and inform the employee directly.
- The summary counts a request in the month of its start date.
- Leave rules (default quota 12 days, Monday to Friday) are constants at the top of the script and easy to change.
