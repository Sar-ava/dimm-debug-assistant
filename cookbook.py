"""Reads the debug cookbook (Excel) that the engineers maintain.

Sheets:
  Failure_Codes  Error Code | Log Pattern | Failure Type | Description | Rework Needed
  Debug_Steps    Failure Type | Step | Instruction
  Rework         Failure Type | Ref Des | Rework Instruction
  DQ_Map         DQ From | DQ To | Ref Des
  TS_Map         Sensor | Ref Des
"""
from openpyxl import load_workbook


def _rows(ws):
    rows = ws.iter_rows(min_row=2, values_only=True)
    return [r for r in rows if r and r[0] is not None]


class Cookbook:
    def __init__(self, path):
        self.path = path
        wb = load_workbook(path, read_only=True, data_only=True)

        self.codes = []
        for code, pattern, ftype, desc, rework in _rows(wb["Failure_Codes"]):
            self.codes.append({
                "code": str(code).strip(),
                "pattern": str(pattern).strip(),
                "type": str(ftype).strip(),
                "description": desc or "",
                "rework": str(rework).strip().upper() == "Y",
            })

        self.steps = {}
        for ftype, num, text in _rows(wb["Debug_Steps"]):
            self.steps.setdefault(ftype, []).append((int(num), text))
        for ftype in self.steps:
            self.steps[ftype].sort()

        self.rework = {ftype: (ref, text) for ftype, ref, text in _rows(wb["Rework"])}
        self.dq_map = [(int(a), int(b), ref) for a, b, ref in _rows(wb["DQ_Map"])]
        self.ts_map = {name: ref for name, ref in _rows(wb["TS_Map"])}
        wb.close()

    def match(self, log_text):
        """Look for each code's pattern in the log. First match wins."""
        for entry in self.codes:
            if entry["pattern"] in log_text:
                return entry
        return None

    def steps_for(self, failure_type):
        return [text for _, text in self.steps.get(failure_type, [])]

    def part_from_dq(self, dq):
        for low, high, ref in self.dq_map:
            if low <= dq <= high:
                return ref
        return None
