"""
Builds the sample data used by the demo:
  data/cookbook.xlsx         - the debug cookbook (what engineers normally keep in Excel)
  data/sap_bom_export.csv    - a BOM export like the one you'd pull from SAP
  data/test_logs/*.log       - tester logs for a handful of sample modules

Everything here is made up: part numbers, work orders, serials, steps.
Run it again any time to reset the sample data.
"""
import csv
import random
from datetime import datetime, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
LOGS = DATA / "test_logs"

# ---------------------------------------------------------------- cookbook

FAILURE_CODES = [
    # code, pattern to look for in the log, failure type, description, rework needed
    ("E101", "ERR_CODE=E101", "SPD_CHECKSUM", "SPD data CRC does not match (bytes 510-511)", "Y"),
    ("E201", "ERR_CODE=E201", "DRAM_DATA_ERROR", "Memory test read back wrong data on one DQ", "Y"),
    ("E301", "ERR_CODE=E301", "PMIC_RAIL_OUT_OF_RANGE", "A PMIC output rail is outside its limits", "Y"),
    ("E401", "ERR_CODE=E401", "TEMP_SENSOR_NO_ACK", "Thermal sensor does not answer on I2C/I3C", "Y"),
    ("E501", "ERR_CODE=E501", "CA_TRAINING_FAIL", "Command/address training failed at the RCD", "Y"),
]

DEBUG_STEPS = {
    "SPD_CHECKSUM": [
        "Re-seat the module and run the SPD read test 3 times. Note if the CRC error repeats.",
        "Reprogram the SPD using the golden file for this part number (SPD tool > Program > {part_number}.bin).",
        "Run the SPD read test again. If it passes, send the module back to full functional test.",
        "If the CRC still fails after reprogramming, the SPD hub is bad. Tag the module for rework (see rework card).",
    ],
    "DRAM_DATA_ERROR": [
        "Check the failing DQ in the log (shown above) and write it on the failure tag.",
        "Clean the gold fingers with IPA and a lint-free swab, let it dry 1 minute.",
        "Re-test the module in a different tester slot.",
        "If the SAME DQ fails again, the DRAM on that DQ is suspect. Tag for rework (see rework card).",
        "If a DIFFERENT DQ fails, or it passes, hold the module and notify the engineer (possible socket issue).",
    ],
    "PMIC_RAIL_OUT_OF_RANGE": [
        "Check the rail and the measured value in the log (shown above).",
        "Inspect the PMIC area (U12, L1, L2) under the scope for damage, lifted leads or solder balls.",
        "Power the module on the bench fixture and measure VDD (TP1), VDDQ (TP2) and VPP (TP3) with the DMM.",
        "If the rail reads low or zero and no visual damage is found, tag for PMIC rework (see rework card).",
        "If an inductor is cracked or missing, write that on the tag so rework replaces the inductor as well.",
    ],
    "TEMP_SENSOR_NO_ACK": [
        "Check which sensor failed in the log (TS0 or TS1).",
        "Inspect that sensor under the scope for solder bridges or tombstoning.",
        "Re-test once. Temp sensors can miss an ACK if the module was not seated fully.",
        "If it fails again, tag for rework on that sensor (see rework card).",
    ],
    "CA_TRAINING_FAIL": [
        "Inspect the gold fingers for scratches, contamination or damaged pins, mainly the CA pins.",
        "Clean the gold fingers with IPA and re-test in a different tester slot.",
        "If it still fails, send the module for X-ray of the RCD (U15) to check for BGA voids or bridges.",
        "If X-ray shows a defect, tag for RCD rework (see rework card). If X-ray is clean, hold for the engineer.",
    ],
}

REWORK = [
    # failure type, which part (ref des, or a rule to work it out from the log), rework instruction
    ("SPD_CHECKSUM", "U11", "Remove the SPD hub {ref} ({old_pn}). Clean pads, replace with {new_pn}. "
                            "Program SPD with the golden file after rework."),
    ("DRAM_DATA_ERROR", "FROM_DQ", "Remove DRAM {ref} ({old_pn}) using BGA profile RW-BGA-02. "
                                   "Clean and inspect pads, replace with {new_pn}. Send for X-ray after reflow."),
    ("PMIC_RAIL_OUT_OF_RANGE", "U12", "Remove PMIC {ref} ({old_pn}) using QFN profile RW-QFN-01. "
                                      "Replace with {new_pn}. Replace L1/L2 as well if noted on the tag."),
    ("TEMP_SENSOR_NO_ACK", "FROM_TS", "Remove temp sensor {ref} ({old_pn}). Replace with {new_pn}. "
                                      "Check for bridges under the scope after rework."),
    ("CA_TRAINING_FAIL", "U15", "Remove RCD {ref} ({old_pn}) using BGA profile RW-BGA-02. "
                                "Replace with {new_pn}. Send for X-ray after reflow."),
]

# DRAM position for each group of 8 DQ lines (10 x8 DRAMs on the sample RDIMM, ECC included)
DQ_MAP = [(i * 8, i * 8 + 7, f"U{i + 1}") for i in range(10)]
TS_MAP = [("TS0", "U13"), ("TS1", "U14")]


def style_sheet(ws, widths):
    head = PatternFill("solid", fgColor="1F4E78")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = head
        cell.alignment = Alignment(vertical="center")
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"


def make_cookbook():
    wb = Workbook()
    ws = wb.active
    ws.title = "Failure_Codes"
    ws.append(["Error Code", "Log Pattern", "Failure Type", "Description", "Rework Needed"])
    for row in FAILURE_CODES:
        ws.append(row)
    style_sheet(ws, {"A": 12, "B": 18, "C": 26, "D": 48, "E": 15})

    ws = wb.create_sheet("Debug_Steps")
    ws.append(["Failure Type", "Step", "Instruction"])
    for ftype, steps in DEBUG_STEPS.items():
        for n, text in enumerate(steps, 1):
            ws.append([ftype, n, text])
    style_sheet(ws, {"A": 26, "B": 7, "C": 100})

    ws = wb.create_sheet("Rework")
    ws.append(["Failure Type", "Ref Des", "Rework Instruction"])
    for row in REWORK:
        ws.append(row)
    style_sheet(ws, {"A": 26, "B": 10, "C": 100})

    ws = wb.create_sheet("DQ_Map")
    ws.append(["DQ From", "DQ To", "Ref Des"])
    for row in DQ_MAP:
        ws.append(row)
    style_sheet(ws, {"A": 10, "B": 10, "C": 10})

    ws = wb.create_sheet("TS_Map")
    ws.append(["Sensor", "Ref Des"])
    for row in TS_MAP:
        ws.append(row)
    style_sheet(ws, {"A": 10, "B": 10})

    wb.save(DATA / "cookbook.xlsx")


# ---------------------------------------------------------------- SAP BOM

ASSEMBLIES = {
    "RD5-32G-4800-A": {"dram": "DR5-16GB-X8-B01", "alt_dram": "DR5-16GB-X8-B02"},
    "RD5-16G-4800-A": {"dram": "DR5-8GB-X8-A03", "alt_dram": ""},
}


def make_bom():
    rows = []
    for asm, p in ASSEMBLIES.items():
        for i in range(1, 11):
            rows.append([asm, f"U{i}", p["dram"], "DRAM DDR5 x8 BGA78", 1, p["alt_dram"]])
        rows += [
            [asm, "U11", "SPDH-5118-C2", "SPD hub with TS, 1 kB", 1, ""],
            [asm, "U12", "PMIC-5100-R1", "PMIC 12V in, 4 outputs", 1, "PMIC-5100-R2"],
            [asm, "U13", "TS-5110-A1", "Temperature sensor", 1, ""],
            [asm, "U14", "TS-5110-A1", "Temperature sensor", 1, ""],
            [asm, "U15", "RCD-5200-B3", "Registering clock driver", 1, ""],
            [asm, "L1", "IND-0806-0R47", "Inductor 0.47uH 0806", 1, ""],
            [asm, "L2", "IND-0806-0R47", "Inductor 0.47uH 0806", 1, ""],
        ]
    with open(DATA / "sap_bom_export.csv", "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["Material", "Ref Des", "Component", "Component Description", "Qty", "Alternate"])
        w.writerows(rows)


# ---------------------------------------------------------------- test logs

STEPS = ["POWER_ON", "PMIC_RAILS", "SPD_READ", "TS_READ", "RCD_CA_TRAINING", "MEMTEST_MARCH_C"]


def step_line(t, name, result, extra=""):
    dots = "." * (20 - len(name))
    return f"[{t:%H:%M:%S}] {name} {dots} {result}  {extra}".rstrip()


def write_log(serial, part, wo, start, fail=None, tester="FT-03", slot=1):
    """fail = (step name, error code, extra fields) or None for a passing run."""
    t = start
    lines = [
        "=== DIMM FUNCTIONAL TEST ===",
        f"Serial Number : {serial}",
        f"Part Number   : {part}",
        f"Work Order    : {wo}",
        f"Tester        : {tester}",
        f"Slot          : {slot}",
        f"Start Time    : {start:%Y-%m-%d %H:%M:%S}",
    ]
    normal = {
        "POWER_ON": f"VIN={random.uniform(11.95, 12.05):.2f}V",
        "PMIC_RAILS": f"VDD={random.uniform(1.096, 1.104):.3f}V VDDQ={random.uniform(1.096, 1.104):.3f}V "
                      f"VPP={random.uniform(1.795, 1.805):.3f}V",
        "SPD_READ": "CRC=OK",
        "TS_READ": f"TS0={random.choice([30.5, 31.0, 31.25])}C TS1={random.choice([30.75, 31.0, 31.5])}C",
        "RCD_CA_TRAINING": "",
        "MEMTEST_MARCH_C": "",
    }
    result, code = "PASS", ""
    for name in STEPS:
        t += timedelta(seconds=2 if name != "MEMTEST_MARCH_C" else 28)
        if fail and fail[0] == name:
            lines.append(step_line(t, name, "FAIL", f"ERR_CODE={fail[1]} {fail[2]}"))
            result, code = "FAIL", fail[1]
            break
        lines.append(step_line(t, name, "PASS", normal[name]))
    lines += [f"Result        : {result}", f"Error Code    : {code or '-'}", f"End Time      : {t:%Y-%m-%d %H:%M:%S}"]
    name = f"{serial}_{start:%Y%m%d_%H%M%S}.log"
    (LOGS / name).write_text("\n".join(lines) + "\n")


def make_logs():
    for old in LOGS.glob("*.log"):
        old.unlink()
    base = datetime(2026, 12, 30, 8, 0, 0)
    P32, P16 = "RD5-32G-4800-A", "RD5-16G-4800-A"
    # serial, part, work order, list of runs (hours after base, failure or None)
    modules = [
        ("SN26A00101", P32, "WO-100245", [(0.5, ("SPD_READ", "E101", "CRC_READ=0x3A7F CRC_CALC=0x9C21"))]),
        ("SN26A00102", P32, "WO-100245", [(0.6, None), (5.2, ("MEMTEST_MARCH_C", "E201",
                                          "ADDR=0x3F2A1C40 DQ=37 EXPECTED=0xA5 ACTUAL=0xA1"))]),
        ("SN26A00103", P32, "WO-100245", [(0.7, ("PMIC_RAILS", "E301", "RAIL=VDDQ MEAS=0.412V LIMIT=1.067-1.133V"))]),
        ("SN26A00104", P16, "WO-100318", [(1.1, ("TS_READ", "E401", "SENSOR=TS1 ADDR=0x1A NO_ACK"))]),
        ("SN26A00105", P16, "WO-100318", [(1.3, ("RCD_CA_TRAINING", "E501", "CA_LANE=CA4 EYE_WIDTH=0UI"))]),
        # failed earlier, reworked, and now passes: should tell the operator there is nothing to debug
        ("SN26A00106", P32, "WO-100245", [(0.9, ("MEMTEST_MARCH_C", "E201",
                                          "ADDR=0x01000A80 DQ=12 EXPECTED=0x5A ACTUAL=0x58")), (9.0, None)]),
        # a code that is not in the cookbook yet
        ("SN26A00107", P16, "WO-100318", [(2.0, ("POWER_ON", "E999", "VIN=11.98V IIN=3.9A LIMIT=2.5A"))]),
        ("SN26A00108", P16, "WO-100318", [(2.4, ("MEMTEST_MARCH_C", "E201",
                                          "ADDR=0x7FF00010 DQ=75 EXPECTED=0xFF ACTUAL=0x7F"))]),
    ]
    for serial, part, wo, runs in modules:
        for hours, fail in runs:
            write_log(serial, part, wo, base + timedelta(hours=hours), fail,
                      tester=random.choice(["FT-01", "FT-02", "FT-03"]), slot=random.randint(1, 8))


if __name__ == "__main__":
    random.seed(7)
    LOGS.mkdir(parents=True, exist_ok=True)
    make_cookbook()
    make_bom()
    make_logs()
    print("Sample data written to", DATA)
