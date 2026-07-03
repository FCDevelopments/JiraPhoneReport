# JiraPhoneReport

Two companion **Jira Service Management compliance audits** that catch phone-provisioning gaps in the employee lifecycle, each producing a color-coded Excel workbook for fast visual triage.

| Script | Catches | Output sheets |
|---|---|---|
| `jira_phone_report.py` | New hires/contractors whose onboarding ticket has **no work phone assigned** | "Has Phone Number" (green) / "No Phone Number" (red) |
| `jira_offboard_report.py` | Departing staff whose offboarding ticket shows a **still-active phone line** | "Remove from Systems" (orange) / "No Phone on Record" (grey) |

Both failure modes are costly and easy to miss: a new employee nobody can reach, or a departed employee still holding an active, billable line.

## Setup

```bash
pip install -r requirements.txt
copy .env.example .env    # then fill in your values
```

1. Get a Jira API token at <https://id.atlassian.com/manage-profile/security/api-tokens>.
2. Find your custom field IDs:

```bash
python jira_phone_report.py --discover
```

This prints every field on a sample ticket — copy the phone/name field IDs (`customfield_XXXXX`) into `.env`.

## Usage

```bash
python jira_phone_report.py       # onboarding audit
python jira_offboard_report.py    # offboarding audit
```

Runs are **incremental**: `last_run.json` tracks the previous run date so each report only pulls tickets created since. Uses Jira Cloud's cursor-based (`nextPageToken`) pagination and handles Atlassian Document Format field values.

## Stack

Python · requests · openpyxl · python-dotenv · Jira REST API v3
