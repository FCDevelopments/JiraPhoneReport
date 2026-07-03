"""
Jira Onboarding Phone Number Report

Inclusion rules:
  - "Onboard new Employee"                  → always included
  - "Onboard new Contractor" / "Professional service provider"
                                            → included ONLY if a work phone is present
  - All other ticket types                  → skipped

Output sheets:
  - "Has Phone Number"  (green)  — employees or contractors with a work phone
  - "No Phone Number"   (red)    — employees with no phone at all

Usage:
  python jira_phone_report.py              # Generate the Excel report
  python jira_phone_report.py --discover   # Print all fields from a sample ticket
"""

import os
import sys
import json
import requests
import urllib3
from requests.auth import HTTPBasicAuth
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from dotenv import load_dotenv
from datetime import datetime

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

load_dotenv()

# ---------------------------------------------------------------------------
# Config — set these in your .env file
# ---------------------------------------------------------------------------
JIRA_URL         = os.getenv("JIRA_URL", "").rstrip("/")
JIRA_EMAIL       = os.getenv("JIRA_EMAIL", "")
JIRA_TOKEN       = os.getenv("JIRA_API_TOKEN", "")
WORK_PHONE_FIELD = os.getenv("WORK_PHONE_FIELD", "")   # e.g. customfield_XXXXX
CELL_PHONE_FIELD = os.getenv("CELL_PHONE_FIELD", "")   # e.g. customfield_XXXXX
NAME_FIELD       = os.getenv("NAME_FIELD", "")
JQL_QUERY        = os.getenv("JQL_QUERY", "")  # override only; dynamic date used by default

STATE_FILE       = os.path.join(os.path.dirname(os.path.abspath(__file__)), "last_run.json")
FALLBACK_DATE    = "2026-02-20"  # used on very first run if no state file exists


def load_last_run():
    if os.path.exists(STATE_FILE):
        with open(STATE_FILE) as f:
            return json.load(f).get("last_run_date")
    return None


def save_last_run(date_str):
    with open(STATE_FILE, "w") as f:
        json.dump({"last_run_date": date_str}, f)

COLUMNS = ["Ticket", "Type", "Employee Name", "Work Phone", "Cell/Personal Phone", "Status", "Created", "Summary"]

# Keywords that appear in the summary after "Onboard new " (case-insensitive)
EMPLOYEE_KEYWORDS    = ["employee"]
CONTRACTOR_KEYWORDS  = ["contractor", "professional service provider"]


def check_config():
    missing = [k for k, v in {"JIRA_URL": JIRA_URL, "JIRA_EMAIL": JIRA_EMAIL, "JIRA_API_TOKEN": JIRA_TOKEN}.items() if not v]
    if missing:
        print(f"ERROR: Missing required .env values: {', '.join(missing)}")
        sys.exit(1)


def auth():
    return HTTPBasicAuth(JIRA_EMAIL, JIRA_TOKEN)


def fetch_all_issues():
    """Fetch every issue matching the JQL using cursor-based pagination."""
    issues = []
    next_page_token = None

    extra_fields = [f for f in [WORK_PHONE_FIELD, CELL_PHONE_FIELD, NAME_FIELD] if f]
    fields = ",".join(["summary", "assignee", "status", "created"] + extra_fields)

    print(f"JQL: {JQL_QUERY}\n")

    while True:
        params = {"jql": JQL_QUERY, "maxResults": 100, "fields": fields}
        if next_page_token:
            params["nextPageToken"] = next_page_token

        resp = requests.get(
            f"{JIRA_URL}/rest/api/3/search/jql",
            auth=auth(),
            headers={"Accept": "application/json"},
            params=params,
            verify=False,
        )
        if resp.status_code != 200:
            print(f"Jira API error {resp.status_code}:\n{resp.text}")
            sys.exit(1)

        data = resp.json()
        issues.extend(data["issues"])
        print(f"  Fetched {len(issues)} tickets...", end="\r")

        if data.get("isLast", True):
            break
        next_page_token = data.get("nextPageToken")

    print(f"\nDone. {len(issues)} tickets retrieved.")
    return issues


def extract_text(value):
    """Pull a plain string out of various Jira field value shapes."""
    if value is None:
        return ""
    if isinstance(value, str):
        return value.strip()
    if isinstance(value, dict):
        if "content" in value:
            return _adf_to_text(value)
        for key in ("value", "name", "displayName", "text", "accountId"):
            if key in value:
                return str(value[key]).strip()
    if isinstance(value, list):
        return ", ".join(extract_text(v) for v in value if v)
    return str(value).strip()


def _adf_to_text(node):
    """Recursively extract plain text from Atlassian Document Format."""
    if isinstance(node, dict):
        if node.get("type") == "text":
            return node.get("text", "")
        return " ".join(_adf_to_text(c) for c in node.get("content", []))
    if isinstance(node, list):
        return " ".join(_adf_to_text(n) for n in node)
    return ""


def classify_ticket(summary):
    """
    Return ("Employee" | "Contractor" | "Professional Service Provider" | None).
    None means the ticket should be skipped entirely.
    """
    lower = summary.lower()
    if any(k in lower for k in EMPLOYEE_KEYWORDS):
        return "Employee"
    if "professional service provider" in lower:
        return "Professional Service Provider"
    if "contractor" in lower:
        return "Contractor"
    return None


def get_employee_name(fields, summary):
    """Return the best available employee name."""
    if NAME_FIELD and fields.get(NAME_FIELD):
        name = extract_text(fields[NAME_FIELD])
        if name:
            return name
    assignee = fields.get("assignee")
    if assignee:
        name = extract_text(assignee)
        if name:
            return name
    return summary


def parse_issues(issues):
    with_phone = []
    without_phone = []
    skipped = 0

    for issue in issues:
        f = issue["fields"]
        summary = f.get("summary", "")
        ticket_type = classify_ticket(summary)

        if ticket_type is None:
            skipped += 1
            continue

        name        = get_employee_name(f, summary)
        status      = extract_text(f.get("status", {}).get("name", ""))
        created     = (f.get("created") or "")[:10]
        work_phone  = extract_text(f.get(WORK_PHONE_FIELD)) if WORK_PHONE_FIELD else ""
        cell_phone  = extract_text(f.get(CELL_PHONE_FIELD)) if CELL_PHONE_FIELD else ""

        # Contractors / PSPs only belong in the report if they have a work phone
        if ticket_type in ("Contractor", "Professional Service Provider") and not work_phone:
            skipped += 1
            continue

        row = {
            "Ticket":             issue["key"],
            "Type":               ticket_type,
            "Employee Name":      name,
            "Work Phone":         work_phone,
            "Cell/Personal Phone": cell_phone,
            "Status":             status,
            "Created":            created,
            "Summary":            summary,
        }

        if work_phone or cell_phone:
            with_phone.append(row)
        else:
            without_phone.append(row)

    if skipped:
        print(f"  Skipped {skipped} tickets (non-employee or contractor without work phone).")

    return with_phone, without_phone


def style_header(cell, fill_color):
    cell.font = Font(bold=True, color="FFFFFF", size=11)
    cell.fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")
    cell.alignment = Alignment(horizontal="center", vertical="center")


def write_sheet(ws, rows, fill_color):
    for col_idx, col_name in enumerate(COLUMNS, 1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        style_header(cell, fill_color)

    for row_idx, row_data in enumerate(rows, 2):
        for col_idx, col_name in enumerate(COLUMNS, 1):
            ws.cell(row=row_idx, column=col_idx, value=row_data.get(col_name, ""))

    for col in ws.columns:
        max_len = max((len(str(cell.value or "")) for cell in col), default=0)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 60)

    ws.freeze_panes = "A2"


def create_report(with_phone, without_phone):
    wb = openpyxl.Workbook()

    ws1 = wb.active
    ws1.title = "Has Phone Number"
    write_sheet(ws1, with_phone, "1E7E34")   # green

    ws2 = wb.create_sheet("No Phone Number")
    write_sheet(ws2, without_phone, "C0392B")  # red

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = os.path.join(os.path.dirname(__file__), f"onboarding_report_{timestamp}.xlsx")
    wb.save(out_path)
    return out_path


def discover_fields():
    """Fetch one ticket and print all its fields — helps identify custom field IDs."""
    print("Fetching one ticket to discover available fields...\n")
    resp = requests.get(
        f"{JIRA_URL}/rest/api/3/search/jql",
        auth=auth(),
        headers={"Accept": "application/json"},
        params={"jql": JQL_QUERY, "maxResults": 1, "fields": "*all"},
        verify=False,
    )
    if resp.status_code != 200:
        print(f"API error {resp.status_code}:\n{resp.text}")
        sys.exit(1)

    data = resp.json()
    if not data["issues"]:
        print("No tickets found matching your JQL. Check your JQL_QUERY in .env.")
        sys.exit(1)

    fields = data["issues"][0]["fields"]
    print(f"Ticket: {data['issues'][0]['key']}\n")
    print(f"{'Field ID':<30} {'Value (preview)'}")
    print("-" * 70)
    for field_id, value in sorted(fields.items()):
        preview = json.dumps(value)[:80] if value is not None else "(empty)"
        print(f"{field_id:<30} {preview}")

    print("\nCopy field IDs into .env as WORK_PHONE_FIELD, CELL_PHONE_FIELD, and NAME_FIELD.")


def main():
    check_config()

    if "--discover" in sys.argv:
        discover_fields()
        return

    # Build JQL dynamically unless a custom JQL_QUERY is set in .env
    global JQL_QUERY
    if not JQL_QUERY:
        last_run = load_last_run()
        since = last_run if last_run else FALLBACK_DATE
        JQL_QUERY = f'summary ~ "Onboard new" AND created >= "{since}" ORDER BY created ASC'
        if last_run:
            print(f"Incremental run: fetching tickets created since {since}.")
        else:
            print(f"First run: fetching all tickets since {since}.")

    run_date = datetime.now().strftime("%Y-%m-%d")

    issues = fetch_all_issues()
    with_phone, without_phone = parse_issues(issues)

    print(f"\n  With phone number : {len(with_phone)}")
    print(f"  Without phone     : {len(without_phone)}")

    out_path = create_report(with_phone, without_phone)
    print(f"\nReport saved to:\n  {out_path}")

    save_last_run(run_date)
    print(f"  Last run saved: {run_date}")


if __name__ == "__main__":
    main()
