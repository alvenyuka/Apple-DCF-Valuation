"""Every figure the READMEs quote, checked against the validator's own output.

The README was corrected by hand on 2026-10-21 (sources, case definitions, what
the validator does not check). Nothing stopped its figures drifting from the
model after that. These tests close the gap: they run the validator with --json,
format each figure at the precision the README prints it, and look for that
exact text in the README.

So if the model changes and $139.50 becomes $141.20, the test fails until the
README says $141.20. If someone edits the README to a figure the model never
produced, the test fails too.
"""
import json
import re
import subprocess
import sys
from pathlib import Path

import pytest

REPO = Path(__file__).resolve().parent.parent
SCRIPT = REPO / "validate_model.py"
COMMITTED_JSON = REPO / "outputs" / "valuation.json"
README = REPO / "README.md"
MODEL_README = REPO / "Apple" / "README.md"
TESTS_DIR = REPO / "tests"


@pytest.fixture(scope="module")
def fresh(tmp_path_factory):
    """A fresh validator run, written to a temporary file and read back."""
    json_file = tmp_path_factory.mktemp("fresh") / "valuation.json"
    result = subprocess.run([sys.executable, str(SCRIPT), f"--json={json_file}"],
                            capture_output=True, text=True, cwd=REPO)
    assert result.returncode == 0, result.stdout + result.stderr
    return json.loads(json_file.read_text(encoding="utf-8"))


def read_text(path):
    """A README's text, with line breaks turned into spaces so a figure split
    across two lines is still found."""
    text = path.read_text(encoding="utf-8")
    return re.sub(r"\s+", " ", text)


# The formats the READMEs use. Money is in millions of USD in the JSON.

def dollars(value):
    """$139.50"""
    return f"${value:,.2f}"


def trillions(millions):
    """$2.05tn"""
    return f"${millions / 1e6:,.2f}tn"


def billions(millions):
    """$41.4bn"""
    return f"${millions / 1e3:,.1f}bn"


def percent_2dp(rate):
    """9.34%"""
    return f"{rate:.2%}"


def percent_1dp(rate):
    """10.0%"""
    return f"{rate:.1%}"


def percent_0dp(rate):
    """83%"""
    return f"{rate:.0%}"


def count_tests():
    """How many test functions the suite holds, counted from the source."""
    total = 0
    for path in sorted(TESTS_DIR.glob("test_*.py")):
        for line in path.read_text(encoding="utf-8").splitlines():
            if line.startswith("def test_"):
                total += 1
    return total


def test_committed_json_matches_a_fresh_run(fresh):
    """outputs/valuation.json in the repo is what the validator writes today."""
    committed = json.loads(COMMITTED_JSON.read_text(encoding="utf-8"))
    assert committed == fresh, "outputs/valuation.json is stale: run python validate_model.py --json"


def test_every_check_passes(fresh):
    """The README says every check matched; the run must agree."""
    assert fresh["all_checks_passed"] is True
    for group in ("accounting_identities", "line_items_traced", "valuation_figures", "ratios"):
        result = fresh["checks"][group]
        assert result["passed"] == result["total"], f"{group}: {result}"


def test_main_readme_figures(fresh):
    """Each figure in README.md, at the precision the README prints it."""
    v = fresh["valuation"]
    checks = fresh["checks"]
    gaps = fresh["advisory"][0]["gaps"]
    expected = [
        f"**{dollars(v['price_per_share'])} a share**",
        f"market price of {dollars(v['reference_price'])}",
        f"give {dollars(v['bear_price_recorded'])} and {dollars(v['bull_price_recorded'])}",
        f"**{percent_2dp(v['implied_wacc'])} a year**",
        f"at {percent_2dp(v['wacc'])}, its WACC",
        f"| Enterprise value (value of the whole business) | {trillions(v['enterprise_value'])} |",
        f"| {billions(v['net_cash'])} |",
        f"| Equity value (what belongs to shareholders) | {trillions(v['equity_value'])} |",
        f"| Value per share | **{dollars(v['price_per_share'])}** |",
        f"| {trillions(v['market_value'])} |",
        f"| Gap between market value and the Base case | {trillions(v['market_minus_equity_value'])} |",
        f"| {percent_0dp(v['terminal_value_share'])} |",
        f"with {percent_0dp(v['terminal_value_share'])} of the value resting on it",
        f"{percent_1dp(v['cost_of_equity'])} cost of equity",
        f"{percent_1dp(v['after_tax_cost_of_debt'])} after-tax cost of debt",
        f"{round((1 - v['debt_weight']) * 100)}/{round(v['debt_weight'] * 100)} weights",
        f"grows {percent_1dp(v['terminal_growth'])} a year forever",
        f"from {dollars(v['sensitivity_low_wacc_up_50bp_g_down_50bp'])} "
        f"to {dollars(v['sensitivity_high_wacc_down_50bp_g_up_50bp'])}",
        f"| {checks['accounting_identities']['passed']} of {checks['accounting_identities']['total']} |",
        f"| {checks['line_items_traced']['passed']} of {checks['line_items_traced']['total']} |",
        f"| {checks['valuation_figures']['passed']} of {checks['valuation_figures']['total']} |",
        f"| {checks['ratios']['passed']} of {checks['ratios']['total']} |",
        f"by {gaps['FY21A']:,}, {gaps['FY22A']:,} and {gaps['FY23A']:,} million dollars",
    ]
    text = read_text(README)
    missing = []
    for snippet in expected:
        if snippet not in text:
            missing.append(snippet)
    assert not missing, "README.md does not show these validator figures:\n" + "\n".join(missing)


def test_model_readme_figures(fresh):
    """Each figure in Apple/README.md, at the precision it prints it."""
    v = fresh["valuation"]
    checks = fresh["checks"]
    last_period = fresh["forecast"][-1]["years_from_valuation_date"]
    expected = [
        f"| {percent_2dp(v['wacc'])} |",
        f"| Terminal growth | {percent_1dp(v['terminal_growth'])} |",
        f"| Enterprise value | {trillions(v['enterprise_value'])} |",
        f"| {billions(v['net_cash'])} |",
        f"| Implied share price | **{dollars(v['price_per_share'])}** |",
        f"| {dollars(v['bear_price_recorded'])} / {dollars(v['bull_price_recorded'])} |",
        f"same cash flows | {percent_2dp(v['implied_wacc'])} |",
        f"**{dollars(v['price_per_share'])}** a share against a **{dollars(v['reference_price'])}** close",
        f"{last_period:.1f} years out, and makes up {percent_0dp(v['terminal_value_share'])} of enterprise",
        f"re-derives {checks['accounting_identities']['total']} identities",
        f"traces {checks['line_items_traced']['total']} line items",
        f"rebuilds {checks['valuation_figures']['total']} valuation figures",
    ]
    text = read_text(MODEL_README)
    missing = []
    for snippet in expected:
        if snippet not in text:
            missing.append(snippet)
    assert not missing, "Apple/README.md does not show these validator figures:\n" + "\n".join(missing)


def test_readme_states_the_test_count():
    """The README says how many tests there are; that count must be the real one."""
    total = count_tests()
    text = read_text(README)
    assert f"the test suite passes ({total} tests)" in text, f"expected '({total} tests)' in README.md"
    assert f"# {total} tests;" in text, f"expected '# {total} tests;' in the How to run block"
