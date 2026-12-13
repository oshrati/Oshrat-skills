---
name: bt-2029-cpur-report
description: "Use when asked to prepare or refresh the weekly 2029 BT Delivery Plan - CPUR report: builds a focused indicator email for BT-538425 (CPUR) and its epics, showing each one's end date plus how it compared a week ago, and opens it as an Outlook draft."
---

# 2029 BT Delivery Plan - CPUR (weekly)

Creates ONE Outlook draft (recipient empty, never sent) with a single table: BT-538425 (CPUR), each
of its epics, and each epic's linked features, one row each (indented by level) - Key, Task,
Assignee, Status, This week (end date), Last week (end date), End change (day delta, red if
slipped / green if pulled in).

```powershell
& c:\Users\omelnik\.venv\Scripts\python.exe c:\Users\omelnik\.copilot\bt-2029\2029_indicators_email.py --cpur --display
```

The draft always carries the saved HTML report file as an attachment (the script's `send_outlook` adds the
`output\...html` it just wrote). If building the draft by hand from a `--no-send` run, attach that HTML file.

Steps: run the command, then report the row count. Remind the user to delete drafts from earlier runs.
Use `--no-send` instead of `--display` for HTML preview only.

Epics whose title says "(Not Committed)" or "(Not Requested)" are left out of the report, even though their
Jira status is "Requested" (the status filter alone does not catch them).

## Deck update (every run, in addition to the email)

The shared deck "2029 BT CDT.pptx" (SharePoint, `wcs2029program`) holds the CPUR slides at positions 29-31
(order is TC1 27, STC 28, CPUR 29-31). After each run, update them to match the new report:

- Slide 29: "CPUR weekly indicator" summary as a plain text box (not a table): week label, task status
  counts (done / in progress / new), end date vs last week counts (no change / no dates), and plan finish.
- Slides 30-31: titles `CPUR (WWnn'yy) - P0 & P1 (2 of 3)` and `CPUR (WWnn'yy) - P1 to P4 (3 of 3)`, where
  WWnn'yy is the current report week.
- Slides 30-31 table headers: "This week WWnn'yy" and "Last week WW(nn-1)'yy", plus the same 14 task rows per slide
  as the email (Key, Task, Assignee, Status, This week, Last week, End change).
- Keep the slide count: the deck is 31 slides (TC1 27, STC 28, CPUR 29-31). Replace only slides 29-31.
- Format: match the slides as they currently look in the deck (slides 29-31 and the TC1/STC slides 27-28).
  Every CPUR slide uses the navy title bar with the `WWnn'yy` badge on the right. Slide 29's summary is a
  plain text box. Slides 30-31 use a table below the title bar.

Method that works: build corrected slides locally with python-pptx, then copy and paste them into the live
deck through desktop PowerPoint COM and delete the old slides. Verify titles, headers, and rows afterwards.
Browser cell editing in the deck is unreliable.

"End date last week" comes from `c:\Users\omelnik\.copilot\bt-2029\cpur_history.json`, a snapshot this
same command appends to on every run - the column looks up the latest snapshot at least 6 days old, so
weekly runs naturally compare against "about a week ago"; the very first run(s) show "&mdash;" until
enough history exists.

To track more estimations this way, add their key(s) to `EXTRA_EPIC_DATES_KEYS` in the shared script.

Shared script, options and maintenance: see `c:\Users\omelnik\.copilot\bt-2029\2029_indicators_email.py`.
