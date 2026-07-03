"""
Jira Offboarding Phone Number Report

Inclusion rules:
  - "Offboard Employee" / "Offboard Contractor" / "Professional Service Provider" → included
  - All other ticket types (e.g. process reviews) → skipped

Output sheets:
  - "Remove from Systems" (orange) — all offboarded users with a phone to deactivate
  - "No Phone on Record"  (grey)   — offboarded users with no phone in Jira

Usage:
  python jira_offboard_report.py              # Generate the Excel report
  python jira_offboard_report.py --discover   # Print all fields from a sample ticket
"""

import os
import sys
import json
import requests
from requests.auth import HTTPBasicAuth
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from dotenv import load_dotenv
from datetime import datetime

load_dotenv()

# ---------------------------------------------------------------------------
# Config — shared with jira_phone_report.py via the same .env
# ---------------------------------------------------------------------------
JIRA_URL         = os.getenv("JIRA_URL", "").rstrip("/")
JIRA_EMAIL       = os.getenv("JIRA_EMAIL", "")
JIRA_TOKEN       = os.getenv("JIRA_API_TOKEN", "")
WORK_PHONE_FIELD = os.getenv("WORK_PHONE_FIELD", "")
CELL_PHONE_FIELD = os.getenv("CELL_PHONE_FIELD", "")
NAME_FIELD       = os.getenv("NAME_FIELD", "")
JQL_QUERY        = os.getenv(
    "OFFBOARD_JQL_QUERY",
    'summary ~ "Offboard" AND created >= "2026-03-17" ORDER BY created ASC'
)

COLUMNS = ["Ticket", "Type", "Employee Name", "Work Phone", "Cell/Personal Phone", "Status", "Created", "Summary"]

EMPLOYEE_KEYWORDS   = ["employee"]
CONTRACTOR_KEYWORDS = ["contractor", "professional service provider"]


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
    if NAME_FIELD and fields.get(NAME_FIELD):
        name = extract_text(fields[NAME_FIELD])
        if name:
            return name
    assignee = fields.get("assignee")
    if assignee:
        name = extract_text(assignee)
        if name:
            return name
    # Fall back: name is usually before " - Offboard" in the summary
    if " - " in summary:
        return summary.split(" - ")[0].strip().title()
    return summary


def parse_issues(issues):
    has_phone = []
    no_phone = []
    skipped = 0

    for issue in issues:
        f = issue["fields"]
        summary = f.get("summary", "")
        ticket_type = classify_ticket(summary)

        if ticket_type is None:
            skipped += 1
            continue

        name       = get_employee_name(f, summary)
        status     = extract_text(f.get("status", {}).get("name", ""))
        created    = (f.get("created") or "")[:10]
        work_phone = extract_text(f.get(WORK_PHONE_FIELD)) if WORK_PHONE_FIELD else ""
        cell_phone = extract_text(f.get(CELL_PHONE_FIELD)) if CELL_PHONE_FIELD else ""

        row = {
            "Ticket":              issue["key"],
            "Type":                ticket_type,
            "Employee Name":       name,
            "Work Phone":          work_phone,
            "Cell/Personal Phone": cell_phone,
            "Status":              status,
            "Created":             created,
            "Summary":             summary,
        }

        if work_phone or cell_phone:
            has_phone.append(row)
        else:
            no_phone.append(row)

    if skipped:
        print(f"  Skipped {skipped} tickets (unrecognized ticket type, e.g. process reviews).")

    return has_phone, no_phone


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


def create_report(has_phone, no_phone):
    wb = openpyxl.Workbook()

    ws1 = wb.active
    ws1.title = "Remove from Systems"
    write_sheet(ws1, has_phone, "C0680A")   # orange — has a phone to deactivate

    ws2 = wb.create_sheet("No Phone on Record")
    write_sheet(ws2, no_phone, "5D6D7E")    # grey — no phone in Jira, still needs system removal

    # Make whichever sheet has data the active (first visible) sheet
    if not has_phone and no_phone:
        wb.active = ws2

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = os.path.join(os.path.dirname(__file__), f"offboard_report_{timestamp}.xlsx")
    wb.save(out_path)
    return out_path


def discover_fields():
    """Fetch one ticket and print all its fields."""
    print("Fetching one offboarding ticket to discover available fields...\n")
    resp = requests.get(
        f"{JIRA_URL}/rest/api/3/search/jql",
        auth=auth(),
        headers={"Accept": "application/json"},
        params={"jql": JQL_QUERY, "maxResults": 1, "fields": "*all"},
    )
    if resp.status_code != 200:
        print(f"API error {resp.status_code}:\n{resp.text}")
        sys.exit(1)

    data = resp.json()
    if not data["issues"]:
        print("No tickets found. Check OFFBOARD_JQL_QUERY in .env.")
        sys.exit(1)

    fields = data["issues"][0]["fields"]
    print(f"Ticket: {data['issues'][0]['key']}\n")
    print(f"{'Field ID':<30} {'Value (preview)'}")
    print("-" * 70)
    for field_id, value in sorted(fields.items()):
        preview = json.dumps(value)[:80] if value is not None else "(empty)"
        print(f"{field_id:<30} {preview}")


def main():
    check_config()

    if "--discover" in sys.argv:
        discover_fields()
        return

    issues = fetch_all_issues()
    has_phone, no_phone = parse_issues(issues)

    print(f"\n  Has phone — remove from systems : {len(has_phone)}")
    print(f"  No phone on record              : {len(no_phone)}")
    print(f"  Total offboarded users          : {len(has_phone) + len(no_phone)}")

    out_path = create_report(has_phone, no_phone)
    print(f"\nReport saved to:\n  {out_path}")


if __name__ == "__main__":
    main()
