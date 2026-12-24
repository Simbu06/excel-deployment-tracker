# Excel Deployment Tracker

Turn customer time ranges in Excel into validated tracker submissions with a local duplicate check.

![Two tasks from a single row — synthetic demo output](docs/snapshot.svg)

**Two tasks from a single row** · [Plain text](docs/output.txt)

The demo creates `example.xlsx` and parses two customer columns on Sheet1. Move the file before repeating the demo. Row one holds the fixed fields, row two identifies customers, and data starts on row three. Empty customer cells are skipped.

```mermaid
flowchart LR
    A["Excel rows"] --> B["Time validation"] --> C["API mapping"] --> D["Task ledger"]
```

## Try it offline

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
