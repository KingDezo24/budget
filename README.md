# Budget

A personal budget and savings app that installs to your phone's home screen.
Live at https://kingdezo24.github.io/budget/

- Monthly budgets for bills and everyday spending, with what's left to spend and how much a day
- Bills paid monthly or less often (every 2, 3 or 6 months, or yearly), with due dates and a one-tap "Mark paid"; for the less frequent ones it sets aside a share each month
- Savings goals: progress, what you need each month to hit the date, and when you'll get there
- Every transaction in one searchable list

## Where your data lives

None of your budget is stored in this repo. Until the Google Sheet connection is set up, everything is saved on the
device you use. Once it's connected, the app syncs to a private Google Sheet through the Apps Script in
`apps-script/Code.gs`, which only answers requests that carry your passcode.
