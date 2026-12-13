---
name: bt-2029-a0-report
description: "Use when asked to prepare or refresh the weekly 2029 BT Delivery Plan - EgP A0 report: builds the SAS / PHY Specs indicator email for the A0 milestone(s) from Jira label BCP_2029 and opens it as an Outlook draft."
---

# 2029 BT Delivery Plan - EgP A0 (weekly)

Creates ONE Outlook draft (never sent) with a summary table and a table per A0 milestone. Recipients and
CC default to `PRODUCT_TO` / `REPORT_CC` in the shared script; pass `--to`/`--cc` to override, or `--to ""`
for an empty recipient field.

```powershell
& c:\Users\omelnik\.venv\Scripts\python.exe c:\Users\omelnik\.copilot\bt-2029\2029_indicators_email.py --product "EgP A0" --display
```

Steps: run the command, then report item count, "not requested" items left out, and items missing FC date.
Remind the user to delete drafts from earlier runs. Use `--no-send` instead of `--display` for HTML preview only.

Shared script, options and maintenance (new milestone keys in `MILESTONE_KEYS`, credentials): see
`c:\Users\omelnik\.copilot\bt-2029\2029_indicators_email.py`.
