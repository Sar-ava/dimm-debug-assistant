"""
Quick summary of output/scan_history.csv: what failed most, and which error codes
operators scanned that the cookbook doesn't cover yet (those are the next ones to write up).

    python report.py
"""
import csv
import sys
from collections import Counter
from pathlib import Path

history = Path(sys.argv[1] if len(sys.argv) > 1 else Path(__file__).parent / "output" / "scan_history.csv")
if not history.exists():
    sys.exit(f"No scan history yet ({history})")

rows = list(csv.DictReader(open(history, newline="")))
status = Counter(r["status"] for r in rows)
types = Counter(r["failure_type"] for r in rows if r["status"] == "FOUND")
parts = Counter(f"{r['rework_ref']} {r['rework_pn']}" for r in rows if r["rework_pn"])
missing = Counter(r["serial"] for r in rows if r["status"] == "UNKNOWN_CODE")

print(f"Scans: {len(rows)}")
for k, v in status.most_common():
    print(f"  {k:<13} {v}")
print("\nFailures by type:")
for k, v in types.most_common():
    print(f"  {k:<24} {v}")
print("\nParts called out for rework:")
for k, v in parts.most_common():
    print(f"  {k:<24} {v}")
if missing:
    print("\nNot in the cookbook yet (check these logs and add the code):")
    for k in missing:
        print(f"  {k}")
