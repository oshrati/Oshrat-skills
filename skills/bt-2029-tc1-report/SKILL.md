---
name: bt-2029-tc1-report
description: "Use when asked to prepare or refresh the weekly 2029 BT Delivery Plan - EgP TC1 report: builds the SAS / PHY Specs indicator email for the TC1 milestone(s) from Jira label BCP_2029 and opens it as an Outlook draft."
---

# 2029 BT Delivery Plan - EgP TC1 (weekly)

Creates ONE Outlook draft (never sent) with a summary table and a table per TC1 milestone. Recipients and
CC default to `PRODUCT_TO` / `REPORT_CC` in the shared script; pass `--to`/`--cc` to override, or `--to ""`
for an empty recipient field.

```powershell
& c:\Users\omelnik\.venv\Scripts\python.exe c:\Users\omelnik\.copilot\bt-2029\2029_indicators_email.py --product "EgP TC1" --display
```

The draft always carries the saved HTML report file as an attachment (the script's `send_outlook` adds the
`output\...html` it just wrote). If building the draft by hand from a `--no-send` run, attach that HTML file.

Steps: run the command, then report item count, "not requested" items left out, and items missing FC date.
Remind the user to delete drafts from earlier runs. Use `--no-send` instead of `--display` for HTML preview only.

## Deck update (every run, in addition to the email)

The shared deck "2029 BT CDT.pptx" (SharePoint, `wcs2029program`) holds the TC1 slide at position 27 (order
is TC1 27, STC 28, CPUR 29-31). After each run, replace it with a native slide that matches the report:

- Title bar: "EgP TC1 weekly indicator" with the badge `WWnn'yy` (current report week), same header style as
  the other slides (navy bar, plain text-box summary).
- Summary as a plain text box, not a table: program/milestone, item count, SAS status (uploaded count),
  PHY Specs status (pending count).
- Table: the same columns and rows as the email (Key, Estimation, System / PHY Owner, PHY Specs status,
  PHY spec ETA, SAS status, SAS due, Dev owner, FC WW), one row per item, with the email's status colouring.
- Keep the slide count: the deck is 31 slides (TC1 27, STC 28, CPUR 29-31). Replace only slide 27.
- Format: match the slides as they currently look in the deck (slide 27 and the STC/CPUR slides 28-31).
  Slide 27 uses the navy title bar with the `WWnn'yy` badge on the right, a plain text-box summary, and a
  table below it.

Method: `c:\Users\omelnik\.copilot\bt-2029\deck\build_tc1_slide.py` builds the slide locally from the base deck
and the email data, render it to check it, then copy it via desktop PowerPoint COM, paste into the live deck,
and delete the old slide 30. The old slide was a picture and cannot be edited in place.

Shared script, options and maintenance (new milestone keys in `MILESTONE_KEYS`, credentials): see
`c:\Users\omelnik\.copilot\bt-2029\2029_indicators_email.py`.
