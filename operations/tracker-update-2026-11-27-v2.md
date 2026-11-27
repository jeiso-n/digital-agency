# Tracker update — 2026-11-27 (version 2)

- Confirmed the first four approved introductory emails were sent on 2026-11-27; the four corresponding prospect rows show `Email Sent` and the first-contact date.
- Added a `Follow-up Plan` worksheet with a first reminder target of 2026-12-01 and a final reminder target of 2026-12-04.
- The plan requires checking Gmail before each reminder, suppressing follow-ups for replies/declines/opt-outs, and stopping after two unanswered reminders.
- Added a parallel-work instruction: qualify the next four prospects rather than waiting for this batch.
- Created a local versioned workbook copy at `operations/versions/Agency_Business_Tracker_2026-11-27-v2.xlsx`; the working workbook remains `operations/Agency_Business_Tracker.xlsx`.

## Data protection

The live workbook stays excluded from Git because the Sales, Clients and Expenses sheets may later contain confidential customer and financial information. Git tracks this non-sensitive change log and the tracker-generation/update scripts instead. Never put a live customer/financial workbook or private customer data in the public repository.
