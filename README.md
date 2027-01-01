# DIMM Debug Assistant

When a memory module (DIMM) fails functional test, the operator usually waits for an engineer to come and debug it. Most failures are the same handful of problems, though, and the engineers already know the steps for each one.

This tool puts those steps in front of the operator the moment they scan the module:

1. **Scan** the failed module's serial number (USB barcode scanner or keyboard).
2. **Find** the latest test log for that serial.
3. **Match** the error code in the log against the patterns in the debug cookbook (an Excel sheet the engineers maintain).
4. **Show** the debug steps for that failure type.
5. If the failure needs rework, **work out which part** to replace (for example, which DRAM sits on the failing DQ). Then **look up its part number** in the SAP BOM export and print a rework card for the rework operator.

The operator doesn't have to open the cookbook or find the right page. The engineer only gets called for failures the cookbook doesn't cover yet, and those show up on a report so they can be written up next.

> This is a sample version I rebuilt at home with made-up data. The version I use at work has the real part numbers, logs and SAP connection, which are confidential. The sample data covers:
> - 5 common DDR5 RDIMM failures
> - sample error codes, part numbers, work orders and serials
> - sample debug steps
>
> The code and the flow are the same idea.

![flow](docs/flow.png)

## Try it

```bash
pip install -r requirements.txt
python debug_assistant.py              # scan loop, debug station
python debug_assistant.py --rework     # scan loop, rework station (rework card only)
python debug_assistant.py SN26A00102   # one serial
python report.py                       # summary of everything scanned so far
```

Sample serials to scan:

| Serial | What's in its latest log |
|---|---|
| SN26A00101 | E101: SPD checksum (CRC) mismatch |
| SN26A00102 | E201: memory test data error on DQ37 (passed once, then failed) |
| SN26A00103 | E301: PMIC VDDQ rail at 0.41 V |
| SN26A00104 | E401: temperature sensor TS1 not answering |
| SN26A00105 | E501: command/address training fail at the RCD |
| SN26A00106 | Failed earlier, reworked, latest run **passed**, so there's nothing to debug |
| SN26A00107 | E999: a code that isn't in the cookbook yet, so the engineer gets called |
| SN26A00108 | E201 on DQ75, 16 GB part (different BOM) |

![debug station](docs/screen_1.png)

Rework station (same scan, only the rework card):

![rework station](docs/screen_2.png)

## How it works in the plant

- **Tester logs:** every functional test writes a log named `<SERIAL>_<YYYYMMDD_HHMMSS>.log` to a shared folder. The tool reads that folder when the serial is scanned, so it always sees the newest run, including a retest that finished a minute ago. At work the logs come out of the test database. Only `tester_logs.py` would change to run a query instead.
- **Cookbook:** `data/cookbook.xlsx` is the engineers' Excel.
  - `Failure_Codes`: error code, the text pattern to look for in the log, failure type, and whether it can need rework.
  - `Debug_Steps`: the numbered operator steps for each failure type.
  - `Rework`: which part to replace and the rework instruction. The instruction is a template that gets the location and part numbers filled in.
  - `DQ_Map` / `TS_Map`: turn a failing DQ or sensor from the log into a board location (U1–U14).

  An engineer can edit and save the Excel while the tool is running. It notices the new file and reloads it on the next scan, with no restart.
- **SAP BOM:** `data/sap_bom_export.csv` has the same columns as a BOM export: assembly, ref designator, component part number, description and alternate. The rework card shows the part to remove, the part to install and any approved alternate.
- **Records:** every scan saves the card as a text file and adds a row to `output/scan_history.csv`. `report.py` summarises that history:
  - which failures come up most
  - which parts get replaced
  - which serials had codes the cookbook doesn't cover yet

## Files

```
debug_assistant.py   scan loop, lookup, card formatting, saving
tester_logs.py       find the latest log for a serial and read it
cookbook.py          read the Excel cookbook
sap_bom.py           look up part numbers in the BOM export
report.py            summary of the scan history
data/                sample cookbook, BOM export and tester logs
tools/               script that regenerates the sample data
tests/               pytest tests for every failure, pass, unknown code, live reload
```

## Tests

```bash
python -m pytest -q
```

15 tests cover:
- each failure code and its rework part (including DQ-to-DRAM mapping on two different BOMs)
- latest-log selection, a latest run that passed, an unknown code and an unknown serial
- a new log or a cookbook edit being picked up while the tool is running
- the scan history

On a laptop a lookup takes well under a millisecond once the cookbook is loaded. Loading the cookbook and BOM takes about 10 ms.
