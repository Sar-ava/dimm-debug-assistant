import csv
import os
import shutil
import sys
import time
from pathlib import Path

import pytest
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from debug_assistant import DEFAULTS, Assistant, format_card, look_up  # noqa: E402
from cookbook import Cookbook  # noqa: E402
from sap_bom import Bom  # noqa: E402

LOGS = DEFAULTS["logs"]


@pytest.fixture(scope="module")
def book():
    return Cookbook(DEFAULTS["cookbook"])


@pytest.fixture(scope="module")
def bom():
    return Bom(DEFAULTS["bom"])


@pytest.mark.parametrize("serial, code, ftype, ref, pn", [
    ("SN26A00101", "E101", "SPD_CHECKSUM", "U11", "SPDH-5118-C2"),
    ("SN26A00102", "E201", "DRAM_DATA_ERROR", "U5", "DR5-16GB-X8-B01"),    # DQ37 -> U5
    ("SN26A00103", "E301", "PMIC_RAIL_OUT_OF_RANGE", "U12", "PMIC-5100-R1"),
    ("SN26A00104", "E401", "TEMP_SENSOR_NO_ACK", "U14", "TS-5110-A1"),     # TS1 -> U14
    ("SN26A00105", "E501", "CA_TRAINING_FAIL", "U15", "RCD-5200-B3"),
    ("SN26A00108", "E201", "DRAM_DATA_ERROR", "U10", "DR5-8GB-X8-A03"),    # DQ75 on the 16 GB part
])
def test_each_failure_gives_steps_and_rework(serial, code, ftype, ref, pn, book, bom):
    r = look_up(serial, LOGS, book, bom)
    assert r["status"] == "FOUND"
    assert r["code"] == code
    assert r["failure_type"] == ftype
    assert len(r["steps"]) >= 4
    assert r["rework"]["ref"] == ref
    assert r["rework"]["old_pn"] == pn
    assert ref in r["rework"]["instruction"] and pn in r["rework"]["instruction"]


def test_uses_latest_log(book, bom):
    # SN26A00102 passed first, then failed. The failure is the one that counts.
    r = look_up("SN26A00102", LOGS, book, bom)
    assert r["log"]["file"] == "SN26A00102_20261230_131200.log"


def test_latest_pass_means_nothing_to_debug(book, bom):
    # SN26A00106 failed, got reworked and passed on the retest
    assert look_up("SN26A00106", LOGS, book, bom)["status"] == "PASSED"


def test_code_not_in_cookbook(book, bom):
    r = look_up("SN26A00107", LOGS, book, bom)
    assert r["status"] == "UNKNOWN_CODE"
    assert "E999" in r["message"]


def test_unknown_serial(book, bom):
    assert look_up("SN00000000", LOGS, book, bom)["status"] == "NO_LOG"


def test_part_number_goes_into_steps(book, bom):
    r = look_up("SN26A00101", LOGS, book, bom)
    assert any("RD5-32G-4800-A.bin" in s for s in r["steps"])


def test_rework_station_hides_debug_steps(book, bom):
    r = look_up("SN26A00103", LOGS, book, bom)
    card = format_card(r, rework_only=True)
    assert "REWORK CARD" in card and "DEBUG STEPS" not in card


@pytest.fixture
def live(tmp_path):
    """A copy of the data so tests can change it while the assistant is running."""
    shutil.copytree(ROOT / "data", tmp_path / "data")
    d = tmp_path / "data"
    app = Assistant(d / "test_logs", d / "cookbook.xlsx", d / "sap_bom_export.csv", tmp_path / "out")
    return app, d, tmp_path


def test_new_log_is_picked_up_without_restart(live):
    app, d, _ = live
    assert app.scan("SN26A00106")[0]["status"] == "PASSED"
    # the module fails again on a later run
    text = (d / "test_logs" / "SN26A00104_20261230_090600.log").read_text()
    (d / "test_logs" / "SN26A00106_20261231_070000.log").write_text(text.replace("SN26A00104", "SN26A00106"))
    r = app.scan("SN26A00106")[0]
    assert r["status"] == "FOUND" and r["code"] == "E401"


def test_cookbook_edit_is_picked_up_without_restart(live):
    app, d, _ = live
    assert app.scan("SN26A00107")[0]["status"] == "UNKNOWN_CODE"

    # engineer adds the new code to the Excel and saves it
    wb = load_workbook(d / "cookbook.xlsx")
    wb["Failure_Codes"].append(["E999", "ERR_CODE=E999", "INPUT_OVERCURRENT", "Input current over limit", "N"])
    wb["Debug_Steps"].append(["INPUT_OVERCURRENT", 1, "Inspect for shorts on the 12 V input caps."])
    wb.save(d / "cookbook.xlsx")
    later = time.time() + 5
    os.utime(d / "cookbook.xlsx", (later, later))

    r = app.scan("SN26A00107")[0]
    assert r["status"] == "FOUND"
    assert r["failure_type"] == "INPUT_OVERCURRENT"
    assert r["rework"] is None


def test_every_scan_is_recorded(live):
    app, _, tmp = live
    for s in ("SN26A00101", "SN26A00106", "SN00000000"):
        app.scan(s)
    rows = list(csv.DictReader(open(tmp / "out" / "scan_history.csv")))
    assert [r["status"] for r in rows] == ["FOUND", "PASSED", "NO_LOG"]
    assert rows[0]["rework_pn"] == "SPDH-5118-C2"
    assert len(list((tmp / "out").glob("*.txt"))) == 3
