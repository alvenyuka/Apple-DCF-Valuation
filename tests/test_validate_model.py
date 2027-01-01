"""Break a copy of the workbook one way at a time and check validate_model.py notices."""
import json
import os
import shutil
import stat
import subprocess
import sys
from pathlib import Path

import openpyxl
import pytest

import xlsx_surgery

REPO = Path(__file__).resolve().parent.parent
MODEL = REPO / "Apple" / "Apple_Financial_Model.xlsx"
SCRIPT = REPO / "validate_model.py"

# Rows in the Validation tab, used to inject faults.
ROW_TOTAL_REVENUE = 18
ROW_BS_HEADER = 35


def _run(workbook: Path):
    """Run the validator on a workbook, returning (exit code, combined output)."""
    result = subprocess.run(
        [sys.executable, str(SCRIPT), str(workbook)],
        capture_output=True,
        text=True,
        cwd=REPO,
    )
    return result.returncode, result.stdout + result.stderr


@pytest.fixture
def workbook_copy(tmp_path):
    """A writable copy of the real model, for one test to damage."""

    def _copy(name="model.xlsx"):
        dst = tmp_path / name
        # copyfile rather than copy: the source may be read-only and copy would
        # carry that across, leaving openpyxl unable to save.
        shutil.copyfile(MODEL, dst)
        os.chmod(dst, stat.S_IWRITE | stat.S_IREAD)
        return dst

    return _copy


def _edit(path: Path, edits):
    """Edit through openpyxl. This wipes every formula result, so use it only for faults caught early."""
    wb = openpyxl.load_workbook(path)
    ws = wb["Validation"]
    for (row, col), value in edits.items():
        ws.cell(row, col).value = value
    wb.save(path)
    wb.close()


def _set_number(path: Path, row: int, col: int, value):
    """Change one number on the Validation tab and nothing else."""
    xlsx_surgery.set_cached_value(path, "Validation", xlsx_surgery.ref(row, col), value)


# The happy path, so a failure elsewhere is not just "the script is broken"

def test_the_real_model_passes():
    """The shipped model's identities all hold. If this fails, either the model
    changed or the validator did, and the other tests cannot be interpreted."""
    code, out = _run(MODEL)
    assert code == 0, out
    assert "accounting identities re-derived independently and matched" in out


def test_advisory_does_not_fail_the_run():
    """The restricted cash difference is printed as a note, not a failure."""
    code, out = _run(MODEL)
    assert code == 0
    assert "NOTE" in out
    assert "advisory" in out


# Arithmetic

def test_broken_total_is_caught(workbook_copy):
    """Total revenue no longer equals its two segments."""
    wb = workbook_copy()
    _set_number(wb, ROW_TOTAL_REVENUE, 2, 1)
    code, out = _run(wb)
    assert code == 1, out
    assert "FAIL" in out
    assert "revenue = products + services" in out


def test_failure_names_the_year_and_the_gap(workbook_copy):
    """The message says which year is wrong and by how much."""
    wb = workbook_copy()
    _set_number(wb, ROW_TOTAL_REVENUE, 2, 1)
    _, out = _run(wb)
    assert "FY21A" in out
    assert "differs by" in out


def test_a_small_rounding_difference_still_passes(workbook_copy):
    """Figures are whole millions on values in the hundreds of billions, so an
    exact-equality test would fail on rounding alone. One million of slack is
    deliberate, and it has to actually be there."""
    wb = workbook_copy()
    original = openpyxl.load_workbook(MODEL, data_only=True)["Validation"].cell(ROW_TOTAL_REVENUE, 2).value
    _set_number(wb, ROW_TOTAL_REVENUE, 2, original + 0.4)
    code, out = _run(wb)
    assert code == 0, out


# Structure

def test_duplicate_row_label_is_rejected(workbook_copy):
    """Two rows sharing a label would make every check on it validate whichever
    came first and report a pass. The validator must refuse rather than pick."""
    wb = workbook_copy()
    book = openpyxl.load_workbook(wb)
    ws = book["Validation"]
    row = ws.max_row + 2
    ws.cell(row, 1).value = "Total revenue (calc)"
    for col in range(2, 7):
        ws.cell(row, col).value = 999
    book.save(wb)
    book.close()

    code, out = _run(wb)
    assert code == 1, out
    assert "Duplicate numeric row labels" in out


def test_a_statement_that_no_longer_matches_the_transcription_is_caught(workbook_copy):
    """Change 2021 sales on the IS sheet only. The totals still add up on the Validation tab,
    so only the comparison between the two sheets can catch it."""
    wb = workbook_copy()
    xlsx_surgery.set_cached_value(wb, "IS", "B8", 1)
    code, out = _run(wb)
    assert code == 1, out
    assert "SRC Products revenue" in out
    assert "20 of 20 accounting identities" in out, (
        "the identities are expected to still pass; that is the point of the test"
    )


def test_mismatched_year_headers_are_rejected(workbook_copy):
    """Comparisons line up by position. If the balance sheet ran over different
    years, every check would still "pass" while comparing the wrong columns."""
    wb = workbook_copy()
    _edit(wb, {(ROW_BS_HEADER, 2): "FY20A"})
    code, out = _run(wb)
    assert code == 1, out
    assert "not laid out over the same years" in out


def test_missing_validation_sheet_is_reported_clearly(workbook_copy, tmp_path):
    """A workbook without a Validation tab should say so and list what it does
    have, rather than raising a KeyError from deep inside openpyxl."""
    wb = workbook_copy()
    book = openpyxl.load_workbook(wb)
    del book["Validation"]
    book.save(wb)
    book.close()

    code, out = _run(wb)
    assert code != 0
    assert "no Validation sheet" in out


def test_missing_file_is_reported_clearly(tmp_path):
    code, out = _run(tmp_path / "does_not_exist.xlsx")
    assert code != 0
    assert "workbook not found" in out


def test_a_terminal_value_discounted_one_period_too_many_is_caught(workbook_copy):
    """A Gordon value discounted one period too far understates enterprise value."""
    wb = workbook_copy()
    xlsx_surgery.set_cached_value(wb, "DCF", "B21", 1454766.0)
    code, out = _run(wb)
    assert code == 1, out
    assert "FAIL  DCF terminal value, discounted from the FY29E year-end" in out


def test_a_wrong_implied_price_is_caught(workbook_copy):
    wb = workbook_copy()
    xlsx_surgery.set_cached_value(wb, "DCF", "B26", 240.05)
    code, out = _run(wb)
    assert code == 1, out
    assert "FAIL  DCF implied share price" in out


def test_undiscounted_multiples_are_caught(workbook_copy):
    """The P/E bar used to apply a multiple to FY29 earnings without discounting."""
    wb = workbook_copy()
    xlsx_surgery.set_cached_value(wb, "DCF", "C69", 345.25)
    code, out = _run(wb)
    assert code == 1, out
    assert "P/E bar" in out


def test_the_run_reports_the_reverse_dcf(workbook_copy):
    code, out = _run(workbook_copy())
    assert code == 0, out
    assert "implies a WACC of" in out


def test_cash_flow_reading_the_wrong_balance_sheet_year_is_caught(workbook_copy):
    """The defect the model used to carry: the cash flow statement took each forecast
    year's working-capital movement from the year before. The validator rebuilds the
    movement from the balance sheet, so the workbook's own wiring cannot hide it."""
    wb = workbook_copy()
    xlsx_surgery.set_cached_value(wb, "CFS", "G13", -14603.0)
    code, out = _run(wb)
    assert code == 1, out
    assert "FAIL  DCF change in working capital = movement in the balance-sheet lines" in out


def test_a_forecast_balance_sheet_that_does_not_balance_is_caught(workbook_copy):
    """With no balancing plug, a missing cash flow shows up as a balance-sheet gap."""
    wb = workbook_copy()
    xlsx_surgery.set_cached_value(wb, "BS", "I15", 1000.0)
    code, out = _run(wb)
    assert code == 1, out
    assert "FAIL  DCF forecast balance sheet balances from its line items" in out


def test_net_cash_from_the_wrong_year_is_caught(workbook_copy):
    """Net cash has to come from the last balance sheet before the valuation date."""
    wb = workbook_copy()
    xlsx_surgery.set_cached_value(wb, "DCF", "B23", 50021.0)
    code, out = _run(wb)
    assert code == 1, out
    assert "FAIL  DCF net cash (FY26E)" in out


# The Ratios tab

def test_the_run_reports_every_ratio(workbook_copy):
    code, out = _run(workbook_copy())
    assert code == 0, out
    assert "19 of 19 Ratios-tab rows rebuilt" in out


def test_a_ratio_on_the_wrong_denominator_is_caught(workbook_copy):
    """FY2021 gross margin computed on cost of sales instead of revenue."""
    wb = workbook_copy()
    xlsx_surgery.set_cached_value(wb, "Ratios", "B7", 152836.0 / 212981.0)
    code, out = _run(wb)
    assert code == 1, out
    assert "FAIL  RAT Gross margin %" in out


def test_roic_without_the_tax_adjustment_is_caught(workbook_copy):
    """FY2025 ROIC left pre-tax is 1 / (1 - 15%) times too high."""
    wb = workbook_copy()
    xlsx_surgery.set_cached_value(wb, "Ratios", "F20", 0.6560270317303788 / 0.85)
    code, out = _run(wb)
    assert code == 1, out
    assert "FAIL  RAT Return on invested capital" in out


# The --json file, which the README test reads

def test_json_flag_leaves_the_console_report_unchanged(tmp_path):
    """--json adds a file and leaves the printed report alone."""
    plain = subprocess.run([sys.executable, str(SCRIPT)],
                           capture_output=True, text=True, cwd=REPO)
    json_file = tmp_path / "valuation.json"
    with_json = subprocess.run([sys.executable, str(SCRIPT), f"--json={json_file}"],
                               capture_output=True, text=True, cwd=REPO)

    assert plain.returncode == 0, plain.stdout + plain.stderr
    assert with_json.returncode == 0, with_json.stdout + with_json.stderr
    assert with_json.stdout == plain.stdout

    summary = json.loads(json_file.read_text(encoding="utf-8"))
    assert summary["all_checks_passed"] is True
    price_line = f"DCF: ${summary['valuation']['price_per_share']:,.2f} a share"
    assert price_line in plain.stdout


def test_json_records_a_failed_run(workbook_copy, tmp_path):
    """A broken workbook still writes its figures, marked as failed."""
    wb = workbook_copy()
    _set_number(wb, ROW_TOTAL_REVENUE, 2, 999999)
    json_file = tmp_path / "valuation.json"
    result = subprocess.run([sys.executable, str(SCRIPT), str(wb), f"--json={json_file}"],
                            capture_output=True, text=True, cwd=REPO)

    assert result.returncode == 1, result.stdout + result.stderr
    summary = json.loads(json_file.read_text(encoding="utf-8"))
    assert summary["all_checks_passed"] is False
    assert summary["checks"]["failed"] > 0
