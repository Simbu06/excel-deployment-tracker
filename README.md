# Excel Deployment Tracker

Turn a timesheet into tracker submissions. Each filled customer cell represents a separate time range.

![Excel sample row for North and South](docs/workbook.svg)

### From one row to two tasks

| Customer | Time range | Duration |
| --- | --- | ---: |
| North · `H9001` | 09:00 – 09:45 | 45 min |
| South · `H9002` | 10:00 – 11:00 | 60 min |

Row one contains the fixed fields. Row two identifies the customers. Work entries begin on row three, and empty customer cells are skipped.

[The workbook demo](demo.py) creates and parses `example.xlsx` locally. Move the file before repeating the demo.

<details>
<summary>View the offline terminal run</summary>

![Two tasks from a single row — synthetic demo output](docs/snapshot.svg)

[Read the demo output](docs/output.txt)

</details>

## Generate a practice workbook

Use Python 3.11 or newer. From the repository root on Linux or macOS, run

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python demo.py
```

For connected runs, copy [`.env.example`](.env.example) to `.env` and supply your own settings. Keep credentials and run data out of Git.

## Review before submission

1. Configure `BASE_URL`, `EMPLOYEE_ID` and `PRODUCTION_GROUP`. The employee ID comes from configuration. Use comma-separated `DELIVERY_CUSTOMER_IDS` for customers that require the delivery subtype.
2. Use the generated layout with valid project and customer values. Run `python upload_tracker.py work.xlsx --dry-run`. This reads API mappings and prints payloads without submitting them.
3. Inspect the dates, customer IDs and times. **`python upload_tracker.py work.xlsx --limit 1` submits one new task** if available. Remove the limit to submit all remaining tasks.

Keep `submitted_tasks.json` private and persistent. A fresh checkout has no record of previous submissions. Reconcile it with the tracker before resuming an existing workload.
