"""Finding and reading tester logs.

Logs are named <SERIAL>_<YYYYMMDD_HHMMSS>.log, so the newest run for a serial
is simply the last one when sorted by name.
"""
import re
from pathlib import Path

FIELD = re.compile(r"(\w+)=(\S+)")


def find_latest_log(log_dir, serial):
    logs = sorted(Path(log_dir).glob(f"{serial}_*.log"))
    return logs[-1] if logs else None


def read_log(path):
    """Returns a dict with the header info, overall result and the failing line (if any)."""
    info = {"file": Path(path).name, "fail_line": "", "fields": {}}
    text = Path(path).read_text()
    info["text"] = text

    for line in text.splitlines():
        if " : " in line:
            key, value = line.split(" : ", 1)
            info[key.strip().lower().replace(" ", "_")] = value.strip()
        elif "] " in line and " FAIL" in line:
            info["fail_line"] = line.strip()
            # pick up the key=value pairs on the failing line: DQ=37, RAIL=VDDQ, SENSOR=TS1 ...
            info["fields"] = dict(FIELD.findall(line))
    return info
