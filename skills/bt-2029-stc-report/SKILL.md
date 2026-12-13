---
name: bt-2029-stc-report
description: "Use when asked to prepare or refresh the weekly 2029 BT Delivery Plan - EgP STC report: builds the SAS / PHY Specs indicator email for all STC milestones (RTL0.8, RTL1.0, TO, IH ...) from Jira label BCP_2029 and opens it as an Outlook draft."
---

# 2029 BT Delivery Plan - EgP STC (weekly)

Creates ONE Outlook draft (never sent) with a summary table and a separate headed table per STC milestone.
Recipients and CC default to `PRODUCT_TO` / `REPORT_CC` in the shared script; pass `--to`/`--cc` to
override, or `--to ""` for an empty recipient field.

```powershell
& c:\Users\omelnik\.venv\Scripts\python.exe c:\Users\omelnik\.copilot\bt-2029\2029_indicators_email.py --product "EgP STC" --display
```

The draft always carries the saved HTML report file as an attachment (the script's `send_outlook` adds the
`output\...html` it just wrote). If building the draft by hand from a `--no-send` run, attach that HTML file.

Steps: run the command, then report item count, "not requested" items left out, and items missing FC date.
Remind the user to delete drafts from earlier runs. Use `--no-send` instead of `--display` for HTML preview only.

Epics whose title says "(Not Committed)" or "(Not Requested)" are left out of the report and the deck, even
though their Jira status is "Requested" (the status filter alone does not catch them).

## Deck update (every run, in addition to the email)

The shared deck "2029 BT CDT.pptx" (SharePoint, `wcs2029program`) holds all STC milestones on ONE slide at
position 28 (order is TC1 27, STC 28, CPUR 29-31). After each run, replace that slide with a native slide
that matches the report:

- Title bar "EgP STC weekly indicator" with the `WWnn'yy` badge, same header style as the TC1 slide 27.
- One table with a merged band row per milestone (RTL0.8, RTL1.0, TO, IH, in that order). Each band shows the
  milestone, its WW and item count, and the SAS and PHY Specs summary. Under each band come that milestone's
  item rows (Key, Estimation, System / PHY Owner, PHY Specs status, PHY spec ETA, SAS status, SAS due, Dev
  owner, FC WW) with the email's status colouring. On IH, the CPUR epic rows sit under BT-538425 with the
  summary merged across the row.

Method: `c:\Users\omelnik\.copilot\bt-2029\deck\build_stc_slides.py` builds the single slide locally from the
base deck (`2029 BT CDT.orig.pptx`) and the STC data in its `MILESTONES` list. Update that list from the
email run first. Render the slide to check it (PowerPoint COM export), copy slide 31 via desktop PowerPoint
COM, delete the old STC slides in the live deck, paste the new slide after slide 27 (TC1), and verify.
Browser cell editing is unreliable, so use paste. Verify the deck is 31 slides afterwards (TC1 27, STC 28,
CPUR 29-31).

For BT-538425 (CPUR), each of its epics is also shown as its own indented row (epic key + epic
summary + the epic's own end date) right under the BT-538425 estimation row, in addition to the
estimation's own FC WW - see `EXTRA_EPIC_DATES_KEYS` in the script to add more estimations like this.

Shared script, options and maintenance (new milestone keys in `MILESTONE_KEYS`, credentials): see
`c:\Users\omelnik\.copilot\bt-2029\2029_indicators_email.py`.
