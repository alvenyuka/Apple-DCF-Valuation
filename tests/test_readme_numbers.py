"""The figures in the README and the notes must match the saved results."""
import csv
import json
import re
import subprocess
import sys
from pathlib import Path

import pytest

REPO = Path(__file__).resolve().parent.parent
# Days from 28 September 2026 to each fiscal year end, in years
YEARS_AWAY = [362 / 365.25, 733 / 365.25, 1097 / 365.25]


def load(name):
    return json.loads((REPO / "outputs" / name).read_text(encoding="utf-8"))


def read(name):
    """A page as one line, without bold marks."""
    text = (REPO / name).read_text(encoding="utf-8").replace("**", "")
    return re.sub(r"\s+", " ", text)


@pytest.fixture(scope="module")
def valuation():
    return load("valuation.json")["valuation"]


@pytest.fixture(scope="module")
def notebook():
    return load("notebook_results.json")


def assert_says(page, sentences):
    text = read(page)
    missing = []
    for sentence in sentences:
        if sentence not in text:
            missing.append(sentence)
    assert not missing, f"{page} does not say:\n" + "\n".join(missing)


def test_saved_valuation_matches_a_fresh_run(tmp_path):
    fresh_file = tmp_path / "valuation.json"
    subprocess.run([sys.executable, str(REPO / "validate_model.py"), f"--json={fresh_file}"],
                   check=True, capture_output=True, cwd=REPO)
    assert json.loads(fresh_file.read_text(encoding="utf-8")) == load("valuation.json")


def test_notebook_used_the_current_workbook(valuation, notebook):
    assert notebook["workbook_sha256"] == load("valuation.json")["workbook_sha256"]
    assert notebook["values_per_share"]["main"] == pytest.approx(valuation["price_per_share"])
    assert notebook["values_per_share"]["cautious"] == pytest.approx(valuation["bear_price_recorded"], abs=0.005)
    assert notebook["values_per_share"]["hopeful"] == pytest.approx(valuation["bull_price_recorded"], abs=0.005)


def test_readme_values(valuation, notebook):
    built = notebook["values_per_share"]
    cash = notebook["after_both_fixes"]["by_cash"]
    profit = notebook["after_both_fixes"]["by_profit"]
    price = valuation["reference_price"]
    assert_says("README.md", [
        f"Cautious case: ${built['cautious']:.2f}, ${cash['Cautious']:.2f}, ${profit['Cautious']:.2f}. "
        f"Main case: ${built['main']:.2f}, ${cash['Main']:.2f}, ${profit['Main']:.2f}. "
        f"Hopeful case: ${built['hopeful']:.2f}, ${cash['Hopeful']:.2f}, ${profit['Hopeful']:.2f}. "
        f"The market price is ${price:.2f}.",
        f"My main estimate is ${built['main']:.2f}. After fixing two weaknesses I found in it, "
        f"that becomes ${cash['Main']:.2f} to ${profit['Main']:.2f}, still about half the market price.",
        f"they would earn {notebook['implied_return']:.2%} a year, or {notebook['implied_return_low']:.2%} "
        f"to {notebook['implied_return_fixed']:.2%} after my fixes. I ask for {valuation['wacc']:.2%}",
        f"rise {notebook['growth_needed_restarted']:.0%} to {notebook['growth_needed_high']:.0%} a year for ten years",
        f"grew {notebook['history_growth']:.1%} a year from 2021 to 2025, then {notebook['growth_2026']:.1%} in 2026",
        f"profit gives ${profit['Main']:.2f}, and from its cash ${cash['Main']:.2f}",
        f"{notebook['terminal_share']:.0%} of the value of the business, before adding its net cash, comes from the years after 2029",
        f"| {notebook['filings']['matched']} of {notebook['filings']['compared']} |",
    ])
    # "Only my hopeful case gets past $338.40", and only when restarted from profit
    others = [built["cautious"], built["main"], built["hopeful"], profit["Cautious"], profit["Main"]]
    others.extend(cash.values())
    assert profit["Hopeful"] > price > max(others)


def test_readme_forecast_check(notebook):
    mine, theirs = notebook["forecast_2026"], notebook["reported_2026"]
    parts = []
    for line in ("Sales", "Operating profit", "Net profit", "Cash after equipment"):
        parts.append(f"{line.lower()} {mine[line] / 1000:.0f} and {theirs[line] / 1000:.0f}")
    sales_2025 = 416161
    assert_says("README.md", [
        ", ".join(parts),
        f"I expected sales to grow {mine['Sales'] / sales_2025 - 1:.1%}. "
        f"They grew {theirs['Sales'] / sales_2025 - 1:.1%}.",
        f"cash came in {1 - theirs['Cash after equipment'] / mine['Cash after equipment']:.0%} lower",
    ])


def test_notes(valuation, notebook):
    v = notebook["values_per_share"]
    cash = notebook["after_both_fixes"]["by_cash"]
    profit = notebook["after_both_fixes"]["by_profit"]
    checks = load("valuation.json")["checks"]
    gaps = load("valuation.json")["advisory"][0]["gaps"]
    assert_says("docs/TECHNICAL_NOTES.md", [
        f"Required return (WACC): {valuation['wacc']:.2%}.",
        f"| Value of the business | ${valuation['enterprise_value'] / 1e6:.2f}tn |",
        f"| Net cash, fiscal 2026 forecast | ${valuation['net_cash'] / 1e3:.1f}bn |",
        f"| Value of the shares | ${valuation['equity_value'] / 1e6:.2f}tn |",
        f"| Market value at $338.40 | ${valuation['market_value'] / 1e6:.2f}tn |",
        f"| No growth at all from 2027 | ${v['no_growth']:.2f} |",
        f"(return 9.90%) | ${v['actual_debt_mix']:.2f} |",
        f"| Beta of 1.3 | ${notebook['value_by_beta']['1.3']:.2f} |",
        f"| Beta of 0.8 | ${notebook['value_by_beta']['0.8']:.2f} |",
        f"growth down half a point | ${valuation['sensitivity_low_wacc_up_50bp_g_down_50bp']:.2f} |",
        f"growth up half a point | ${valuation['sensitivity_high_wacc_down_50bp_g_up_50bp']:.2f} |",
        f"| Restart from the reported 2026 profit | ${v['restarted_profit']:.2f} |",
        f"| Restart from the reported 2026 cash | ${v['restarted_cash']:.2f} |",
        f"fading from 6.7% to 2.5% | ${v['ten_more_years']:.2f} |",
        f"for both gives ${v['matched_shares']:.2f}.",
        f"| Cautious | 11.0% | ${v['cautious']:.2f} | ${cash['Cautious']:.2f} | ${profit['Cautious']:.2f} |",
        f"| Main | 9.3% | ${v['main']:.2f} | ${cash['Main']:.2f} | ${profit['Main']:.2f} |",
        f"| Hopeful | 7.8% | ${v['hopeful']:.2f} | ${cash['Hopeful']:.2f} | ${profit['Hopeful']:.2f} |",
        f"the return is {notebook['implied_return_fixed']:.2%} with the ten more years",
        f"they are {notebook['implied_return_low']:.2%} and {notebook['growth_needed_high']:.1%}.",
        f"a return of {notebook['implied_return']:.2%}, or cash growth after 2029 of {notebook['growth_needed']:.1%}",
        f"the growth needed is {notebook['growth_needed_restarted']:.1%}",
        f"= liabilities + equity | {checks['accounting_identities']['passed']} of {checks['accounting_identities']['total']} |",
        f"statement sheets | {checks['line_items_traced']['passed']} of {checks['line_items_traced']['total']} |",
        f"| Valuation figures | {checks['valuation_figures']['passed']} of {checks['valuation_figures']['total']} |",
        f"| Ratios | {checks['ratios']['passed']} of {checks['ratios']['total']} |",
        f"by {gaps['FY21A']:,}, {gaps['FY22A']:,} and {gaps['FY23A']:,} million dollars",
    ])


def test_both_fixes_worked_out_again(notebook):
    """The headline test, redone here without the notebook's functions."""
    reported = {}
    with open(REPO / "Apple" / "Source_filings" / "fy2026_reported.csv", encoding="utf-8") as handle:
        for row in csv.DictReader(handle):
            reported[row["line"]] = float(row["value"])
    net_cash = (reported["Cash and equivalents"] + reported["Marketable securities (current)"]
                + reported["Marketable securities (non-current)"] - reported["Commercial paper"]
                - reported["Term debt (current)"] - reported["Term debt (non-current)"])
    reported_cash = reported["Cash from operating activities"] - reported["Capital expenditures"]

    with open(REPO / "outputs" / "scenario_cash.csv", encoding="utf-8") as handle:
        cases = list(csv.DictReader(handle))
    assert len(cases) == 3
    for case in cases:
        rate, forever = float(case["required_return"]), float(case["long_run_growth"])
        scales = {
            "by_profit": reported["Operating income"] / float(case["operating_profit_2026"]),
            "by_cash": reported_cash / float(case["cash_after_equipment_2026"]),
        }
        growth = float(case["cash_2029"]) / float(case["cash_2028"]) - 1
        for name, scale in scales.items():
            value = 0
            for year, away in zip((2027, 2028, 2029), YEARS_AWAY):
                amount = float(case[f"cash_{year}"]) * scale
                value += amount / (1 + rate) ** away
            for step in range(1, 11):
                amount = amount * (1 + growth + (forever - growth) * step / 11)
                away = away + 1
                value += amount / (1 + rate) ** away
            value += amount * (1 + forever) / (rate - forever) / (1 + rate) ** away
            per_share = (value + net_cash) / reported["Diluted shares"]
            assert per_share == pytest.approx(notebook["after_both_fixes"][name][case["case"]], abs=0.01)


def notebook_output():
    cells = json.loads((REPO / "notebooks/01_Guided_Model_Walkthrough.ipynb").read_text(encoding="utf-8"))["cells"]
    pieces = []
    for cell in cells:
        for output in cell.get("outputs", []):
            pieces.append("".join(output.get("text", [])))
            pieces.append("".join(output.get("data", {}).get("text/plain", [])))
    return " ".join("\n".join(pieces).split())


def test_readme_build_steps(valuation, notebook):
    with open(REPO / "outputs" / "scenario_cash.csv", encoding="utf-8") as handle:
        main = [case for case in csv.DictReader(handle) if case["case"] == "Main"][0]
    business = valuation["enterprise_value"] / 1000
    later = business * notebook["terminal_share"]
    assert_says("README.md", [
        f"${float(main['cash_2027']) / 1000:.0f}bn in 2027, rising to ${float(main['cash_2029']) / 1000:.0f}bn in 2029",
        f"at {valuation['wacc']:.2%} a year",
        f"| Cash from 2027 to 2029 | ${business - later:,.0f}bn |",
        f"| All cash after 2029 | ${later:,.0f}bn |",
        f"| Cash and investments, less debt (my forecast for the end of fiscal 2026) | ${valuation['net_cash'] / 1000:.1f}bn |",
        f"${notebook['values_per_share']['main']:.2f} each",
        "from 18.7% of sales to 26.2%. In 2025 they kept 75.4% of each dollar after direct costs, against 36.8% for products",
    ])
    printed = notebook_output()
    assert "Services share of sales: 18.7% in 2021, 26.2% in 2025" in printed
    assert "Services margin in 2025: 75.4%, products 36.8%" in printed
