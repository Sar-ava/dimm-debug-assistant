"""
DIMM debug assistant

The operator scans a failed module. The script finds the latest test log for that
serial, pulls the error code out of it, looks the code up in the debug cookbook
(Excel) and prints the debug steps. If the failure needs rework it also looks up
the part to replace in the SAP BOM export and prints a rework card.

    python debug_assistant.py                 # scan loop (barcode scanner or keyboard)
    python debug_assistant.py SN26A00102      # one serial and exit
    python debug_assistant.py --rework        # rework station: only the rework card
"""
import argparse
import csv
import os
import sys
from datetime import datetime
from pathlib import Path

from cookbook import Cookbook
from sap_bom import Bom
from tester_logs import find_latest_log, read_log

HERE = Path(__file__).resolve().parent
DEFAULTS = {
    "logs": HERE / "data" / "test_logs",
    "cookbook": HERE / "data" / "cookbook.xlsx",
    "bom": HERE / "data" / "sap_bom_export.csv",
    "out": HERE / "output",
}


def look_up(serial, log_dir, book, bom):
    """Everything the operator needs for one serial, as a dict."""
    result = {"serial": serial, "status": "", "steps": [], "rework": None}

    log_path = find_latest_log(log_dir, serial)
    if log_path is None:
        result["status"] = "NO_LOG"
        result["message"] = f"No test log found for {serial}. Check the serial or ask if the module was tested."
        return result

    log = read_log(log_path)
    result["log"] = log
    result["part_number"] = log.get("part_number", "")
    result["work_order"] = log.get("work_order", "")

    if log.get("result") == "PASS":
        result["status"] = "PASSED"
        result["message"] = (f"Latest test passed ({log.get('start_time')}). Nothing to debug. "
                             "Make sure this is the right module.")
        return result

    entry = book.match(log["text"])
    if entry is None:
        result["status"] = "UNKNOWN_CODE"
        result["message"] = (f"Error code {log.get('error_code', '?')} is not in the cookbook yet. "
                             "Hold the module and call the engineer.")
        return result

    result["status"] = "FOUND"
    result["code"] = entry["code"]
    result["failure_type"] = entry["type"]
    result["description"] = entry["description"]
    result["steps"] = [s.format(part_number=result["part_number"]) for s in book.steps_for(entry["type"])]

    if entry["rework"] and entry["type"] in book.rework:
        result["rework"] = rework_card(entry["type"], log, book, bom, result["part_number"])
    return result


def rework_card(failure_type, log, book, bom, part_number):
    ref, template = book.rework[failure_type]
    fields = log["fields"]

    # some failures point at a location in the log instead of a fixed part
    if ref == "FROM_DQ":
        ref = book.part_from_dq(int(fields.get("DQ", -1)))
    elif ref == "FROM_TS":
        ref = book.ts_map.get(fields.get("SENSOR", ""))

    if not ref:
        return {"error": "Could not work out which part to replace from the log. Call the engineer."}

    part = bom.lookup(part_number, ref)
    if part is None:
        return {"error": f"{ref} not found in the BOM for {part_number}. Check the SAP BOM."}

    return {
        "ref": ref,
        "old_pn": part["Component"],
        "description": part["Component Description"],
        "alternate": part["Alternate"],
        "instruction": template.format(ref=ref, old_pn=part["Component"], new_pn=part["Component"]),
    }


def format_card(r, rework_only=False):
    line = "=" * 72
    out = [line, f" SERIAL {r['serial']}"]
    if r.get("part_number"):
        out.append(f" Part number {r['part_number']}    Work order {r['work_order']}")
    if r.get("log"):
        out.append(f" Log {r['log']['file']}  (tester {r['log'].get('tester')}, slot {r['log'].get('slot')})")
    out.append(line)

    if r["status"] != "FOUND":
        out += [f" >> {r['message']}", line]
        return "\n".join(out)

    if rework_only and not r["rework"]:
        out += [f" >> {r['code']} {r['failure_type']} has no rework in the cookbook. Send back to debug.", line]
        return "\n".join(out)

    out.append(f" ERROR CODE   {r['code']}  -  {r['failure_type']}")
    out.append(f" What it is   {r['description']}")
    out.append(f" From the log {r['log']['fail_line']}")
    if not rework_only:
        out.append("")
        out.append(" DEBUG STEPS")
        for n, step in enumerate(r["steps"], 1):
            out.append(f"  {n}. {step}")

    rw = r["rework"]
    if rw:
        out.append("")
        out.append(" REWORK CARD" if rework_only else " REWORK CARD (only if the steps above say to tag for rework)")
        if "error" in rw:
            out.append(f"  !! {rw['error']}")
        else:
            out.append(f"  Location     {rw['ref']}")
            out.append(f"  Remove       {rw['old_pn']}  ({rw['description']})")
            alt = f"   (alternate allowed: {rw['alternate']})" if rw["alternate"] else ""
            out.append(f"  Install      {rw['old_pn']}{alt}")
            out.append(f"  Instruction  {rw['instruction']}")
    out.append(line)
    return "\n".join(out)


def save(r, card, out_dir):
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    (out_dir / f"{r['serial']}_{stamp}.txt").write_text(card + "\n")

    history = out_dir / "scan_history.csv"
    new_file = not history.exists()
    with open(history, "a", newline="") as f:
        w = csv.writer(f)
        if new_file:
            w.writerow(["scanned_at", "serial", "part_number", "work_order", "status", "error_code",
                        "failure_type", "rework_ref", "rework_pn"])
        rw = r.get("rework") or {}
        w.writerow([datetime.now().isoformat(timespec="seconds"), r["serial"], r.get("part_number", ""),
                    r.get("work_order", ""), r["status"], r.get("code", ""), r.get("failure_type", ""),
                    rw.get("ref", ""), rw.get("old_pn", "")])


class Assistant:
    """Keeps the cookbook loaded and reloads it when the engineers save a new version."""

    def __init__(self, logs, cookbook_path, bom_path, out, rework_only=False):
        self.logs, self.cookbook_path, self.bom_path, self.out = logs, cookbook_path, bom_path, out
        self.rework_only = rework_only
        self._book_mtime = None
        self.book = None
        self.bom = Bom(bom_path)
        self.reload_if_changed()

    def reload_if_changed(self):
        mtime = os.path.getmtime(self.cookbook_path)
        if mtime != self._book_mtime:
            self.book = Cookbook(self.cookbook_path)
            if self._book_mtime is not None:
                print("(cookbook updated, reloaded)")
            self._book_mtime = mtime

    def scan(self, serial):
        self.reload_if_changed()
        result = look_up(serial, self.logs, self.book, self.bom)
        card = format_card(result, self.rework_only)
        save(result, card, self.out)
        return result, card


def main():
    p = argparse.ArgumentParser(description="Scan a failed DIMM and get the debug steps.")
    p.add_argument("serial", nargs="?", help="serial number (leave out to start the scan loop)")
    p.add_argument("--logs", default=DEFAULTS["logs"], help="folder with tester logs")
    p.add_argument("--cookbook", default=DEFAULTS["cookbook"], help="debug cookbook .xlsx")
    p.add_argument("--bom", default=DEFAULTS["bom"], help="SAP BOM export .csv")
    p.add_argument("--out", default=DEFAULTS["out"], help="where cards and scan history go")
    p.add_argument("--rework", action="store_true", help="rework station: show only the rework card")
    args = p.parse_args()

    app = Assistant(args.logs, args.cookbook, args.bom, args.out, rework_only=args.rework)

    if args.serial:
        print(app.scan(args.serial.strip().upper())[1])
        return

    station = "REWORK station" if args.rework else "DEBUG station"
    print(f"DIMM debug assistant ({station}). Scan a serial number (or type it and press Enter). Q to quit.")
    while True:
        try:
            serial = input("\nScan serial > ").strip().upper()
        except (EOFError, KeyboardInterrupt):
            print()
            break
        if serial in ("Q", "QUIT", "EXIT"):
            break
        if serial:
            print(app.scan(serial)[1])


if __name__ == "__main__":
    sys.exit(main())
