# Oshrat skills

Copilot skills for the weekly 2029 BT Delivery Plan reports.

| Skill | Report |
|---|---|
| `skills/bt-2029-a0-report` | EgP A0 SAS / PHY Specs indicators |
| `skills/bt-2029-tc1-report` | EgP TC1 SAS / PHY Specs indicators |
| `skills/bt-2029-stc-report` | EgP STC milestones (RTL0.8, RTL1.0, TO, IH ...) |
| `skills/bt-2029-cpur-report` | CPUR (BT-538425) epics end dates vs. last week |

## Install

1. Copy `skills/*` to `%USERPROFILE%\.copilot\skills\`.
2. Copy `bt-2029/` to `%USERPROFILE%\.copilot\bt-2029\`.
3. Put Jira credentials in a `.env` file (`JIRA_URL`, `JIRA_EMAIL`, `JIRA_API_TOKEN`). Never commit it.
4. Install dependencies: `requests`, `python-dotenv`, `pywin32`, `python-pptx`.

Not included (internal data): `cpur_history.json` (created on first CPUR run) and the base deck
`deck/2029 BT CDT.orig.pptx` that the slide builders need.
