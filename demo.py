"""Create and parse a synthetic workbook locally without contacting the tracker."""
from pathlib import Path
from openpyxl import Workbook
from upload_tracker import load_template, parse_customer_header, parse_time_range

path = Path("example.xlsx")
if path.exists():
    raise SystemExit("Move example.xlsx before generating another sample.")
book = Workbook()
sheet = book.active
sheet.title = "Sheet1"
sheet.append(["Date", "Employee ID", "Sub-project", "Production Group",
              "Task Type", "Sub-task Type", "Customer", None,
              "Status", "Working Day", "Comments"])
sheet.append([None] * 6 + ["North (H9001)", "South (H9002)"])
sheet.append(["2026-01-05", "DEMO", "Sample", "Demo", "Production", "Review",
              "09:00 - 09:45", "10:00 - 11:00", "completed", True, "Sample"])
book.save(path)
data, raw, columns = load_template(path)
assert len(data) == 1 and len(columns) == 2
print("Sheet1  /  1 row  /  2 customers")
for header, column in columns:
    name, code = parse_customer_header(header)
    start, end = parse_time_range(raw.iloc[0, column])
    print(f"{code}   {name:<8} {start} to {end}")
