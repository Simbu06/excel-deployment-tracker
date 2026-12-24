import argparse
import json
import os
import re
import sys
from datetime import datetime, time
from pathlib import Path

import pandas as pd
import requests
from dotenv import load_dotenv

load_dotenv()

BASE_URL = os.getenv("BASE_URL", "").rstrip("/")
EMPLOYEE_ID = os.getenv("EMPLOYEE_ID", "")
PRODUCTION_GROUP = os.getenv("PRODUCTION_GROUP", "")
DEFAULT_STATUS = os.getenv("DEFAULT_TASK_STATUS", "completed")
DEFAULT_WORKING_DAY = os.getenv("DEFAULT_WORKING_DAY", "true").lower() == "true"
LEDGER_FILE = Path(__file__).resolve().parent / "submitted_tasks.json"

# These customers always use Data extraction & Delivery when their
# customer cell contains data. Customer IDs are used to make this rule
# independent of name spelling/formatting in Excel.
DELIVERY_CUSTOMER_IDS = {v.strip() for v in os.getenv("DELIVERY_CUSTOMER_IDS", "").split(",") if v.strip()}
DELIVERY_SUBTASK_NAME = "Data extraction & Delivery"

# Customer columns are between "Customer" and "Status" in the user's template.
FIXED_COLUMNS = {
    "Date", "Employee ID", "Sub-project", "Production Group",
    "Task Type", "Sub-task Type", "Customer",
    "Status", "Working Day", "Comments"
}

TIME_RE = re.compile(r"^\s*(\d{1,2}:\d{2})\s*[-–—]\s*(\d{1,2}:\d{2})\s*$")


def normalize_customer_name(value):
    """Normalize customer names for matching Excel headers to API names."""
    text = str(value or "").strip()
    text = re.sub(r"\s+", " ", text)
    text = re.sub(r"[,.]+$", "", text).strip()
    return text.casefold()


def parse_customer_header(value):
    """Return (display_name, explicit_customer_id) from e.g. 'Sample Co (H9001)'."""
    text = str(value or "").strip()
    m = re.match(r"^(.*?)\s*\((H\d+)\)\s*$", text, flags=re.I)
    if m:
        return m.group(1).strip(), m.group(2).upper()
    return text, None


def api_get(session, path, params=None):
    r = session.get(BASE_URL + path, params=params, timeout=30)
    r.raise_for_status()
    return r.json()


def load_template(path):
    # The user's template has a two-row header:
    # row 1 = fixed field names + a "Customer" marker
    # row 2 = actual customer names across the columns.
    raw = pd.read_excel(path, sheet_name="Sheet1", header=None)
    if len(raw) < 3:
        raise ValueError("Tracker template must contain two header rows and at least one data row.")

    header_row = raw.iloc[0].tolist()
    customer_name_row = raw.iloc[1].tolist()

    fixed_required = [
        "Date", "Employee ID", "Sub-project", "Production Group",
        "Task Type", "Sub-task Type", "Customer", "Status",
        "Working Day", "Comments"
    ]

    positions = {}
    for i, value in enumerate(header_row):
        if pd.notna(value) and str(value).strip():
            positions[str(value).strip()] = i

    missing = [c for c in fixed_required if c not in positions]
    if missing:
        raise ValueError(f"Missing required template columns: {missing}")

    customer_marker = positions["Customer"]
    status_pos = positions["Status"]
    if status_pos <= customer_marker:
        raise ValueError("Template must place customer columns between Customer and Status.")

    # Keep customer columns as (display name, physical column index).
    # This preserves duplicate names such as the two Sample Co columns.
    customer_columns = []
    for col_idx in range(customer_marker, status_pos):
        name = customer_name_row[col_idx] if col_idx < len(customer_name_row) else None
        if pd.notna(name) and str(name).strip():
            customer_columns.append((str(name).strip(), col_idx))

    # Data begins after the two header rows.
    data = raw.iloc[2:].copy()
    data = data.dropna(how="all")

    # Convert fixed fields into named columns while retaining physical customer columns.
    df = pd.DataFrame(index=data.index)
    for field, col_idx in positions.items():
        df[field] = data.iloc[:, col_idx]

    return df.reset_index(drop=True), data.reset_index(drop=True), customer_columns


def fetch_mappings(session, task_type_name):
    customers = api_get(session, "/api/customers", {"empid": EMPLOYEE_ID})
    subprojects = api_get(session, "/api/sub-projects", {"production_group": PRODUCTION_GROUP})

    # The current application behavior already showed Production -> 2.
    # We still keep task type configurable instead of guessing other types.
    known_task_types = {"Production": 2}
    if task_type_name not in known_task_types:
        raise ValueError(
            f"Task Type '{task_type_name}' is not configured. "
            "Add its numeric task_type_id to TASK_TYPE_IDS in the script."
        )
    task_type_id = known_task_types[task_type_name]

    subtypes = api_get(
        session,
        "/api/tasks/subtypes",
        {"task_type_id": task_type_id, "production_group": PRODUCTION_GROUP},
    )

    customer_map = {}
    customer_name_by_id = {}
    for c in customers:
        name = str(c.get("customer_name", "")).strip()
        cid = str(c.get("customerid", "")).strip()
        if name and cid:
            customer_map.setdefault(normalize_customer_name(name), []).append(cid)
            customer_name_by_id.setdefault(cid, name)

    subtype_map = {
        str(s["sub_task_name"]).strip(): str(s["sub_task_type_id"])
        for s in subtypes
    }

    return customer_map, subtype_map, subprojects, customer_name_by_id


def parse_time_range(value):
    if pd.isna(value):
        return None

    text = str(value).strip()
    if not text:
        return None

    m = TIME_RE.match(text)
    if not m:
        raise ValueError(
            f"Invalid time range '{text}'. Use HH:MM - HH:MM, e.g. 00:00 - 00:20"
        )

    start, end = m.groups()
    # Validate actual clock values.
    for x in (start, end):
        datetime.strptime(x, "%H:%M")
    return start, end


def date_string(value):
    if pd.isna(value):
        raise ValueError("Task Date is empty")
    return pd.to_datetime(value).strftime("%Y-%m-%d")


def bool_value(value, default=True):
    if pd.isna(value) or str(value).strip() == "":
        return default
    v = str(value).strip().lower()
    if v in {"true", "1", "yes", "y"}:
        return True
    if v in {"false", "0", "no", "n"}:
        return False
    raise ValueError(f"Working Day must be TRUE/FALSE, got '{value}'")


def build_tasks(df, raw_data, customer_columns, customer_map, subtype_map, customer_name_by_id):
    tasks = []
    errors = []

    for idx, row in df.iterrows():
        excel_row = idx + 2

        # IMPORTANT:
        # A row is processed only if at least one customer cell contains a
        # non-empty time range. Completely empty customer cells are ignored.
        filled_customer_cells = []
        for customer_name, col_idx in customer_columns:
            cell = raw_data.iloc[idx, col_idx]
            if not pd.isna(cell) and str(cell).strip():
                filled_customer_cells.append((customer_name, cell))

        if not filled_customer_cells:
            continue

        try:
            task_date = date_string(row["Date"])
            empid = EMPLOYEE_ID
            sub_project = str(row["Sub-project"]).strip()
            production_group = str(row["Production Group"]).strip() or PRODUCTION_GROUP
            task_type = str(row["Task Type"]).strip()
            subtype = str(row["Sub-task Type"]).strip()
            status = str(row["Status"]).strip() if not pd.isna(row["Status"]) else DEFAULT_STATUS
            working_day = bool_value(row["Working Day"], DEFAULT_WORKING_DAY)
            comments = "" if pd.isna(row["Comments"]) else str(row["Comments"]).strip()

            if not task_type:
                raise ValueError("Task Type is empty")
            if not subtype:
                raise ValueError("Sub-task Type is empty")
            if subtype not in subtype_map:
                raise ValueError(f"Sub-task Type '{subtype}' not found in API")

            task_type_ids = {"Production": "2"}
            if task_type not in task_type_ids:
                raise ValueError(
                    f"Task Type '{task_type}' is not configured. "
                    "Currently configured: Production=2"
                )

            # Only process customer cells that actually contain data.
            for customer, cell in filled_customer_cells:
                parsed = parse_time_range(cell)
                if not parsed:
                    # A non-empty cell that is not a valid time range is an error.
                    raise ValueError(
                        f"Customer '{customer}' has invalid/non-empty value '{cell}'. "
                        "Use HH:MM - HH:MM."
                    )

                customer_header = str(customer).strip()
                customer_name, explicit_id = parse_customer_header(customer_header)
                candidates = customer_map.get(normalize_customer_name(customer_name), [])

                if explicit_id:
                    if explicit_id in candidates:
                        customer_id = explicit_id
                    elif explicit_id in customer_name_by_id:
                        customer_id = explicit_id
                    else:
                        raise ValueError(
                            f"Customer '{customer_header}' uses ID '{explicit_id}', but that ID was not returned by the API"
                        )
                else:
                    if not candidates:
                        raise ValueError(f"Customer '{customer_header}' not found in API")
                    if len(candidates) > 1:
                        raise ValueError(
                            f"Customer '{customer_header}' has multiple IDs: {', '.join(candidates)}. "
                            "Use Customer Name (Hxxxx) in the Excel header."
                        )
                    customer_id = candidates[0]

                start_time, end_time = parsed
                # Use the API's canonical customer name in the submitted payload.
                customer_name = customer_name_by_id.get(customer_id, customer_name)

                # Customer-specific override. For configured customers, a
                # filled cell must always become Data extraction & Delivery.
                if customer_id in DELIVERY_CUSTOMER_IDS:
                    if DELIVERY_SUBTASK_NAME not in subtype_map:
                        raise ValueError(
                            f"Required sub-task '{DELIVERY_SUBTASK_NAME}' was not returned by the API"
                        )
                    effective_subtask_id = subtype_map[DELIVERY_SUBTASK_NAME]
                else:
                    effective_subtask_id = subtype_map[subtype]

                tasks.append({
                    "empid": empid,
                    "task_mode": "task",
                    "task_date": task_date,
                    "customer_id": customer_id,
                    "project_name": customer_name,
                    "sub_project": sub_project,
                    "production_group": production_group,
                    "task_type_id": task_type_ids[task_type],
                    "sub_task_type_id": effective_subtask_id,
                    "start_time": start_time,
                    "end_time": end_time,
                    "task_status": status,
                    "comments": comments,
                    "is_working_day": working_day,
                    "_excel_row": excel_row,
                })

        except Exception as e:
            errors.append({"excel_row": excel_row, "error": str(e)})

    return tasks, errors



def task_key(payload):
    """Create a stable fingerprint for a tracker task."""
    fields = (
        "empid", "task_mode", "task_date", "customer_id", "project_name",
        "sub_project", "production_group", "task_type_id", "sub_task_type_id",
        "start_time", "end_time", "task_status", "comments", "is_working_day",
    )
    return json.dumps({k: payload.get(k) for k in fields}, sort_keys=True, separators=(",", ":"))


def load_ledger():
    if not LEDGER_FILE.exists():
        return {}
    try:
        data = json.loads(LEDGER_FILE.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except Exception as e:
        print(f"WARNING: Could not read {LEDGER_FILE.name}: {e}")
        print("Starting with an empty submission ledger.")
        return {}


def save_ledger(ledger):
    tmp = LEDGER_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(ledger, indent=2, ensure_ascii=False), encoding="utf-8")
    tmp.replace(LEDGER_FILE)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "excel",
        nargs="?",
        default="Tracker_Template.xlsx",
        help="Excel filename/path. Defaults to Tracker_Template.xlsx in this folder."
    )
    parser.add_argument("--dry-run", action="store_true", help="Validate and show payloads without submitting")
    parser.add_argument("--limit", type=int, default=None, help="Submit only the first N new tasks")
    args = parser.parse_args()

    # If a relative filename is supplied, resolve it relative to this script's folder.
    excel_path = Path(args.excel)
    if not excel_path.is_absolute():
        excel_path = Path(__file__).resolve().parent / excel_path

    if not excel_path.exists():
        raise FileNotFoundError(f"Excel file not found: {excel_path}")

    session = requests.Session()
    session.headers.update({
        "Accept": "*/*",
        "Content-Type": "application/json",
        "Referer": BASE_URL + "/",
        "User-Agent": "DeploymentTrackerAutomation/1.0",
    })

    df, raw_data, customer_columns = load_template(excel_path)
    non_empty_types = [str(v).strip() for v in df["Task Type"].tolist() if pd.notna(v) and str(v).strip()]
    task_type_for_lookup = non_empty_types[0] if non_empty_types else "Production"
    customer_map, subtype_map, _, customer_name_by_id = fetch_mappings(session, task_type_for_lookup)

    tasks, errors = build_tasks(df, raw_data, customer_columns, customer_map, subtype_map, customer_name_by_id)

    print(f"Rows read: {len(df)}")
    print(f"Customer columns: {len(customer_columns)}")
    print(f"Tasks discovered: {len(tasks)}")
    print(f"Validation errors: {len(errors)}")

    if errors:
        print("\nVALIDATION ERRORS")
        for e in errors:
            print(f"Row {e['excel_row']}: {e['error']}")
        print("\nNothing was submitted.")
        sys.exit(1)

    if args.dry_run:
        print("\nDRY RUN - NOTHING WILL BE SUBMITTED\n")
        for i, task in enumerate(tasks, 1):
            payload = {k: v for k, v in task.items() if not k.startswith("_")}
            print(f"{i}. {payload}")
        return

    # Duplicate protection: every successful submission is recorded locally.
    # Future runs skip the same task automatically. No manual marking is required.
    ledger = load_ledger()
    candidates = []
    skipped = 0
    for task in tasks:
        payload = {k: v for k, v in task.items() if not k.startswith("_")}
        key = task_key(payload)
        if key in ledger:
            skipped += 1
            continue

        # Migration safety: these customers may have been submitted before
        # this rule was added using Data extraction (subtask 11). If that
        # legacy task is already in the ledger, skip it rather than creating
        # a duplicate with the new subtask 12.
        if payload["customer_id"] in DELIVERY_CUSTOMER_IDS:
            legacy_payload = dict(payload)
            legacy_payload["sub_task_type_id"] = subtype_map.get("Data extraction", "11")
            legacy_key = task_key(legacy_payload)
            if legacy_key in ledger:
                skipped += 1
                continue

        candidates.append((task, payload, key))

    print(f"\nAlready submitted/skipped: {skipped}")
    print(f"New tasks available: {len(candidates)}")

    if args.limit is not None:
        if args.limit <= 0:
            print("ERROR: --limit must be greater than 0")
            sys.exit(1)
        candidates = candidates[:args.limit]

    print(f"Submitting {len(candidates)} new task(s)...")

    success = 0
    failed = 0

    for i, (task, payload, key) in enumerate(candidates, 1):
        try:
            r = session.post(BASE_URL + "/api/tracker", json=payload, timeout=30)
            if 200 <= r.status_code < 300:
                success += 1
                ledger[key] = {
                    "submitted_at": datetime.now().isoformat(timespec="seconds"),
                    "task": payload,
                }
                save_ledger(ledger)
                print(f"[SUCCESS] {i}/{len(candidates)} {payload['task_date']} {payload['project_name']} {payload['start_time']}-{payload['end_time']}")
            else:
                failed += 1
                print(f"[FAILED] {i}/{len(candidates)} HTTP {r.status_code}: {r.text[:500]}")
        except Exception as e:
            failed += 1
            print(f"[FAILED] {i}/{len(candidates)} {e}")

    print(f"\nCompleted. Discovered={len(tasks)}, Skipped={skipped}, Success={success}, Failed={failed}")
    if failed:
        sys.exit(2)


if __name__ == "__main__":
    main()
