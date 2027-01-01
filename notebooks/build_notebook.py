"""Write notebooks/01_Guided_Model_Walkthrough.ipynb. Edit this file, not the notebook.

    python notebooks/build_notebook.py
    jupyter nbconvert --to notebook --execute --inplace notebooks/01_Guided_Model_Walkthrough.ipynb
"""
from pathlib import Path

import nbformat as nbf

NOTEBOOK = Path(__file__).resolve().parent / "01_Guided_Model_Walkthrough.ipynb"
cells = []


def md(text):
    cells.append(nbf.v4.new_markdown_cell(text.strip("\n")))


def code(text):
    cells.append(nbf.v4.new_code_cell(text.strip("\n")))


md("""
# Is Apple worth $338.40 a share?

That was the closing price on 28 September 2026. I built an Excel model from Apple's annual reports to estimate
what a share is worth from the cash the company should earn. My main estimate is **$139.50**.

This notebook checks the figures I copied, rebuilds that estimate outside Excel, and then tries to prove it wrong.
Money is in millions of US dollars unless a line says otherwise. Apple's fiscal year ends in late September.
""")

# ---------------------------------------------------------------- 1
md("""
## 1. Inspect the statements

The workbook holds Apple's income statement, balance sheet and cash flow statement: five reported years and my
forecast for the next four.
""")
code("""
import json
import sys
from pathlib import Path

import matplotlib.pyplot as plt
import openpyxl
import pandas as pd

# The notebook sits one folder below the project
REPO = Path.cwd()
if REPO.name == "notebooks":
    REPO = REPO.parent
sys.path.insert(0, str(REPO))
WORKBOOK = REPO / "Apple" / "Apple_Financial_Model.xlsx"

income_raw = pd.read_excel(WORKBOOK, sheet_name="IS", header=3, index_col=0, nrows=41)
income_raw.iloc[:14, :5]
""")
md("""
The sheet is laid out for reading, not for calculating. It has blank rows, a row of dates under the header, section titles with no
numbers, and a dash where 2021 has no earlier year to compare with. I tidy all three statements the same way.
""")
code("""
YEARS = ["2021", "2022", "2023", "2024", "2025", "2026E", "2027E", "2028E", "2029E"]


def tidy(table):
    # Drop spacer rows and the row of dates, which have no name
    table = table[table.index.notna()].copy()
    # Some names are indented with spaces
    table.index = table.index.str.strip()
    # Turn the dash into a missing value
    table = table.apply(pd.to_numeric, errors="coerce")
    # Drop section titles, which have no numbers
    table = table.dropna(how="all")
    table.columns = YEARS
    return table


balance_raw = pd.read_excel(WORKBOOK, sheet_name="BS", header=2, index_col=0, usecols="B:K", nrows=44)
cash_raw = pd.read_excel(WORKBOOK, sheet_name="CFS", header=3, index_col=0, nrows=30)

income = tidy(income_raw)
balance = tidy(balance_raw)
cash = tidy(cash_raw)

print("Income statement:", len(income_raw), "rows, then", len(income))
print("Balance sheet:   ", len(balance_raw), "rows, then", len(balance))
print("Cash flow:       ", len(cash_raw), "rows, then", len(cash))
print("Missing values left:", int(income.isna().sum().sum() + balance.isna().sum().sum() + cash.isna().sum().sum()))
""")
md("""
The one missing value is 2021's growth rate.

### Did I copy the figures correctly?

`check_filings.py` opens the PDFs Apple published and reads the figure beside each line, for 2022 to 2025.
""")
code("""
import check_filings

filed = pd.DataFrame(check_filings.compare())
filed["match"] = (filed["workbook"] - filed["filed"]).abs() < 0.001

print(filed["match"].sum(), "of", len(filed), "figures match Apple's filings")
filed.groupby(["sheet", "year"])["match"].agg(["sum", "count"]).unstack("year")["sum"]
""")
md("""
They all match now. The first time I ran this, six did not. I had also copied the 2022 dividend wrongly, which these PDFs
do not show. All seven are fixed in the workbook:

| Line | Year | I had | Apple reported |
|---|---|---:|---:|
| Basic earnings per share | 2025 | $7.50 | $7.49 |
| Diluted shares (millions) | 2024 | 15,409 | 15,408 |
| Diluted shares (millions) | 2025 | 15,004 | 15,005 |
| Dividends per share | 2022 | $0.91 | $0.90 |
| Dividends per share | 2023 | $0.95 | $0.94 |
| Dividends per share | 2024 | $0.99 | $0.98 |
| Dividends per share | 2025 | $1.06 | $1.02 |

None of them feeds the $139.50, but my older checker missed them because it only compared the workbook with itself.

### Do the statements add up?

Each total should equal the lines above it, in all nine years. The table shows the largest gap found.
""")
code("""
gaps = {
    "Revenue = products + services":
        income.loc["Products revenue"] + income.loc["Services revenue"] - income.loc["Total revenue"],
    "Gross profit = revenue - cost of sales":
        income.loc["Total revenue"] - income.loc["Total cost of sales"] - income.loc["Gross profit"],
    "Operating income = gross profit - operating expenses":
        income.loc["Gross profit"] - income.loc["Total operating expenses"] - income.loc["Operating income"],
    "Net income = pre-tax income - tax":
        income.loc["Pre-tax income"] - income.loc["Income tax expense"] - income.loc["NET INCOME"],
    "Assets = liabilities + equity":
        balance.loc["TOTAL ASSETS"] - balance.loc["Total Liabilities"] - balance.loc["Total Shareholders' Equity"],
    "Ending cash = beginning cash + change":
        cash.loc["Cash & equivalents, beginning"] + cash.loc["Net change in cash"] - cash.loc["Cash & equivalents, ending"],
    "Cash flow statement cash = balance sheet cash":
        cash.loc["Cash & equivalents, ending"] - balance.loc["Cash & cash equivalents"],
}
largest_gap = {}
for rule, gap in gaps.items():
    largest_gap[rule] = gap.abs().max()
print(pd.Series(largest_gap).round(1).to_string())
print()
print("Cash gap by year:", gaps["Cash flow statement cash = balance sheet cash"].round(0).astype(int).to_dict())
""")
md("""
Only the last rule fails, and only for 2021 to 2023. In those years Apple's cash flow statement included restricted cash,
which the balance sheet lists elsewhere. I kept both figures as filed.
""")

# ---------------------------------------------------------------- 2
md("""
## 2. What the last five years show
""")
code("""
fig, (left, right) = plt.subplots(1, 2, figsize=(11, 3.8))

# Sales by segment, reported years only
reported = YEARS[:5]
products = income.loc["Products revenue", reported] / 1000
services = income.loc["Services revenue", reported] / 1000
left.bar(reported, products, color="#9aa5b1", label="Products")
left.bar(reported, services, bottom=products, color="#1f5f8b", label="Services")
left.set_title("Sales, $ billions")
left.legend(frameon=False, loc="upper left", ncol=2)
left.set_ylim(0, 500)

# What each segment keeps after direct costs
product_margin = 1 - income.loc["Cost of products", reported] / income.loc["Products revenue", reported]
service_margin = 1 - income.loc["Cost of services", reported] / income.loc["Services revenue", reported]
right.plot(reported, product_margin * 100, color="#9aa5b1", marker="o", label="Products")
right.plot(reported, service_margin * 100, color="#1f5f8b", marker="o", label="Services")
right.set_title("Gross margin, % of sales")
right.set_ylim(0, 100)
right.legend(frameon=False, loc="center right")
for ax in (left, right):
    ax.spines[["top", "right"]].set_visible(False)
plt.tight_layout()
plt.show()

profit = income.loc["Operating income"]
history_growth = (profit["2025"] / profit["2021"]) ** (1 / 4) - 1
print(f"Services share of sales: {services['2021'] / (products['2021'] + services['2021']):.1%} in 2021, "
      f"{services['2025'] / (products['2025'] + services['2025']):.1%} in 2025")
print(f"Services margin in 2025: {service_margin['2025']:.1%}, products {product_margin['2025']:.1%}")
print(f"Operating profit growth, 2021 to 2025: {history_growth:.1%} a year")
""")
md("""
Product sales barely moved. Services grew every year and keep about twice as much of each dollar, so most of my forecast profit
growth comes from Services: 10.5% a year, against about 3% for products.
""")

# ---------------------------------------------------------------- 3
md("""
## 3. Was my forecast any good?

Apple has since reported fiscal 2026, so I can mark my own work. The figures come from the SEC's data for the 10-K filed on
3 November 2026. "Cash after equipment" is cash from operations less spending on equipment.
""")
code("""
reported_2026 = pd.read_csv(REPO / "Apple" / "Source_filings" / "fy2026_reported.csv", index_col="line")["value"]
reported_cash = reported_2026["Cash from operating activities"] - reported_2026["Capital expenditures"]

forecast_check = pd.DataFrame({
    "My forecast": [income.loc["Total revenue", "2026E"], income.loc["Operating income", "2026E"],
                    income.loc["NET INCOME", "2026E"],
                    cash.loc["Cash from operating activities", "2026E"] + cash.loc["Capital expenditures", "2026E"]],
    "Apple reported": [reported_2026["Total revenue"], reported_2026["Operating income"],
                       reported_2026["Net income"], reported_cash],
}, index=["Sales", "Operating profit", "Net profit", "Cash after equipment"])
forecast_check["Difference, %"] = (forecast_check["Apple reported"] / forecast_check["My forecast"] - 1) * 100

print(f"Sales growth: I forecast {income.loc['Total revenue', '2026E'] / income.loc['Total revenue', '2025'] - 1:.1%}, "
      f"Apple reported {reported_2026['Total revenue'] / income.loc['Total revenue', '2025'] - 1:.1%}")
print(f"Operating profit growth: Apple reported "
      f"{reported_2026['Operating income'] / income.loc['Operating income', '2025'] - 1:.1%}")
print(f"Sales already public on the valuation date (nine months): "
      f"{reported_2026['Revenue in the first nine months']:,.0f}")
forecast_check.round({"My forecast": 0, "Apple reported": 0, "Difference, %": 1})
""")
code("""
fig, ax = plt.subplots(figsize=(8, 3.8))
positions = range(len(forecast_check))
for i in positions:
    mine = forecast_check["My forecast"].iloc[i] / 1000
    theirs = forecast_check["Apple reported"].iloc[i] / 1000
    ax.bar(i - 0.2, mine, width=0.38, color="#9aa5b1", label="My forecast" if i == 0 else None)
    ax.bar(i + 0.2, theirs, width=0.38, color="#1f5f8b", label="Apple reported" if i == 0 else None)
    ax.text(i - 0.2, mine + 6, f"{mine:,.0f}", ha="center", fontsize=9)
    ax.text(i + 0.2, theirs + 6, f"{theirs:,.0f}", ha="center", fontsize=9)
ax.set_xticks(list(positions), forecast_check.index)
ax.set_title("Fiscal 2026: my forecast against what Apple reported, $ billions", loc="left")
ax.set_yticks([])
ax.spines[["top", "right", "left"]].set_visible(False)
ax.legend(frameon=False)
plt.tight_layout()
plt.savefig(REPO / "images" / "forecast_vs_reported.png", dpi=150)
plt.show()
""")
md("""
I was too low on sales and profit, and too high on cash. I also made an avoidable mistake. Nine months of these sales were already
public on 28 September, and they left only $72.5 billion for the last quarter to reach my forecast. Apple sold $102.5 billion in that
quarter a year earlier. I should have updated 2026 before valuing the company. Section 5 shows what difference it makes.
""")

# ---------------------------------------------------------------- 4
md("""
## 4. Value the cash

A **discounted cash flow** adds up the cash a business should produce, and counts later cash for less because buyers have to wait
for it and may not get it.

First, the return a buyer should ask for. It blends what shareholders want (a safe rate plus a premium for risk) and what lenders
charge.
""")
code("""
inputs = openpyxl.load_workbook(WORKBOOK, data_only=True)["Assumptions"]
safe_rate = inputs["B45"].value
risk_premium = inputs["B46"].value
beta = inputs["B47"].value
loan_rate = inputs["B49"].value
tax_rate = inputs["B50"].value
debt_share = inputs["B52"].value
long_run_growth = inputs["B55"].value
shares = inputs["B58"].value
market_price = inputs["B59"].value

# Shareholders: safe rate plus a premium scaled by how much Apple moves with the market
shareholder_return = safe_rate + beta * risk_premium
# Lenders: interest reduces tax, so it costs less than the headline rate
lender_return = loan_rate * (1 - tax_rate)
required_return = (1 - debt_share) * shareholder_return + debt_share * lender_return

print(f"Shareholders {shareholder_return:.1%}, lenders {lender_return:.1%}, blended {required_return:.2%}")
""")
md("""
Next, the cash itself. I start from operating profit, take off tax, add back depreciation (a cost that uses no cash), then subtract
new equipment and add cash released by day-to-day operations.
""")
code("""
forecast_years = ["2026E", "2027E", "2028E", "2029E"]

cash_build = pd.DataFrame({
    "Operating profit after tax": income.loc["Operating income"] * (1 - income.loc["Effective tax rate"]),
    "Depreciation": cash.loc["Depreciation & amortization"],
    "Equipment bought": cash.loc["Capital expenditures"],
    "Day-to-day operations": cash.loc["Changes in working capital & other"],
}).loc[forecast_years]
cash_build["Free cash flow"] = cash_build.sum(axis=1)
cash_build.T.round(0)
""")
md("""
Fiscal 2026 ended two days before the valuation date, so its cash is already in the bank and counts as net cash. The other three
years are discounted. After 2029 I assume cash grows 2.5% a year forever, which gives one "terminal" value for everything later.
""")
code("""
valuation_date = pd.Timestamp("2026-09-28")
year_ends = pd.to_datetime(["2027-09-25", "2028-09-30", "2029-09-29"])
years_away = []
for day in year_ends:
    years_away.append((day - valuation_date).days / 365.25)
future_cash = cash_build.loc[["2027E", "2028E", "2029E"], "Free cash flow"].tolist()

# What Apple holds, less what it owes, at the end of fiscal 2026
holdings = ["Cash & cash equivalents", "Short-term marketable securities", "Long-term marketable securities"]
debts = ["Commercial paper", "Current portion of LT debt", "Long-term debt"]
net_cash = balance.loc[holdings, "2026E"].sum() - balance.loc[debts, "2026E"].sum()


def value_per_share(cash_flows, required, net_cash, shares, later_growth=(), forever=long_run_growth):
    # later_growth lists extra yearly growth rates between 2029 and the "forever" stage
    total = 0
    for amount, years in zip(cash_flows, years_away):
        total += amount / (1 + required) ** years
    amount = cash_flows[-1]
    years = years_away[-1]
    for growth in later_growth:
        amount = amount * (1 + growth)
        years = years + 1
        total += amount / (1 + required) ** years
    terminal = amount * (1 + forever) / (required - forever) / (1 + required) ** years
    return (total + terminal + net_cash) / shares


main_value = value_per_share(future_cash, required_return, net_cash, shares)
three_years = 0
for amount, years in zip(future_cash, years_away):
    three_years += amount / (1 + required_return) ** years
business_value = main_value * shares - net_cash
terminal_share = 1 - three_years / business_value

# The same company with no growth at all, as a floor to compare with
no_growth_value = (future_cash[0] / required_return + net_cash) / shares

excel_value = openpyxl.load_workbook(WORKBOOK, data_only=True)["DCF"]["B26"].value
assert abs(main_value - excel_value) < 0.01, "the notebook and Excel disagree"

print(f"Cash for 2027 to 2029: ${three_years / 1000:,.0f}bn in today's money")
print(f"Everything after 2029: ${(business_value - three_years) / 1000:,.0f}bn, or {terminal_share:.0%} of the business")
print(f"Net cash: ${net_cash / 1000:,.1f}bn")
print(f"Value per share: ${main_value:.2f}, and Excel says ${excel_value:.2f}")
print(f"With no growth at all: ${no_growth_value:.2f}")

# Net cash is after my forecast 2026 buybacks, but the share count is the 2025 average from before them
matched_value = value_per_share(future_cash, required_return, net_cash, income.loc["Diluted shares outstanding (M)", "2026E"])
print(f"With my forecast 2026 share count instead: ${matched_value:.2f}")
print(f"Market price: ${market_price:.2f}")
""")
md("""
My rebuild agrees with Excel, so the arithmetic is right. The weak point is that 83% of the value sits after 2029, where I am
guessing. The rest of the notebook tests that guess.

The share count is also a year older than the net cash. Matching them adds about $3.50, so I left the published figure alone.
""")

# ---------------------------------------------------------------- 5
md("""
## 5. Try to prove it wrong

The result is less than half the market price. Before believing that, I looked for ways my model could be too low.

**The forecast is short.** Cash grows about 6.7% in 2029 and then drops straight to 2.5%. A company does not slow down overnight,
so I add ten years in which growth fades evenly.
""")
code("""
last_growth = future_cash[2] / future_cash[1] - 1


def fading_growth(start, end):
    # Ten yearly growth rates stepping evenly from the 2029 rate towards the long-run rate
    rates = []
    for year in range(1, 11):
        rates.append(start + (end - start) * year / 11)
    return rates


fade = fading_growth(last_growth, long_run_growth)
faded_value = value_per_share(future_cash, required_return, net_cash, shares, fade)
print(f"Growth in 2029: {last_growth:.1%}, fading to {fade[-1]:.1%} in 2039")
print(f"Value per share with ten more years: ${faded_value:.2f}")
""")
md("""
**The starting point was wrong.** Apple's 2026 profit was 10.8% above my forecast, but its cash was 11.4% below. So I restart the
forecast both ways: scaled up by profit, and scaled down by cash. Both use Apple's reported net cash and share count.

Profit is the steadier guide, because I had counted on a one-off $18.8 billion of cash from day-to-day operations in 2026. Using it
assumes cash catches up with profit. The results came out five weeks after the valuation date, so this checks the model. It is not
an estimate I could have made that day.
""")
code("""
profit_ratio = forecast_check.loc["Operating profit", "Apple reported"] / forecast_check.loc["Operating profit", "My forecast"]
cash_ratio = (forecast_check.loc["Cash after equipment", "Apple reported"]
              / forecast_check.loc["Cash after equipment", "My forecast"])

reported_net_cash = (reported_2026["Cash and equivalents"] + reported_2026["Marketable securities (current)"]
                     + reported_2026["Marketable securities (non-current)"] - reported_2026["Commercial paper"]
                     - reported_2026["Term debt (current)"] - reported_2026["Term debt (non-current)"])
reported_shares = reported_2026["Diluted shares"]


def scale(cash_flows, ratio):
    scaled = []
    for amount in cash_flows:
        scaled.append(amount * ratio)
    return scaled


profit_scaled_cash = scale(future_cash, profit_ratio)
restarted_value = value_per_share(profit_scaled_cash, required_return, reported_net_cash, reported_shares)
cash_scaled_cash = scale(future_cash, cash_ratio)
restarted_low = value_per_share(cash_scaled_cash, required_return, reported_net_cash, reported_shares)
print(f"Reported net cash: ${reported_net_cash / 1000:,.1f}bn")
print(f"Restarted from reported profit: ${restarted_value:.2f}")
print(f"Restarted from reported cash:   ${restarted_low:.2f}")
""")
md("""
**The required return may be too high.** I used a round 10% for debt. At the market price, debt is a much smaller share of Apple,
which pushes the return up and the value down. A lower beta (Apple moving less with the market) does the opposite.
""")
code("""
total_debt = balance.loc[debts, "2026E"].sum()
actual_debt_share = total_debt / (total_debt + market_price * shares)
actual_mix_return = (1 - actual_debt_share) * shareholder_return + actual_debt_share * lender_return
actual_mix_value = value_per_share(future_cash, actual_mix_return, net_cash, shares)
print(f"Debt at {actual_debt_share:.1%} of the total: required return {actual_mix_return:.2%}, value ${actual_mix_value:.2f}")

beta_values = {}
for test_beta in [0.8, 0.9, 1.0, 1.1, 1.2, 1.3]:
    test_return = (1 - debt_share) * (safe_rate + test_beta * risk_premium) + debt_share * lender_return
    beta_values[test_beta] = value_per_share(future_cash, test_return, net_cash, shares)
print("Value by beta:")
print(pd.Series(beta_values).round(2).to_string())
""")
md("""
**The assumptions may be wrong together.** The workbook has a cautious and a hopeful case, which change growth, margins, tax and the
required return at the same time. I switched the workbook to each case, saved its cash flows, and now apply the same two fixes
to all three: restart from the reported 2026 results, and let growth fade over ten more years.
""")
code("""
cases = pd.read_csv(REPO / "outputs" / "scenario_cash.csv", index_col="case")

rows = []
for case, row in cases.iterrows():
    case_cash = [row["cash_2027"], row["cash_2028"], row["cash_2029"]]
    required = row["required_return"]
    forever = row["long_run_growth"]
    as_built = value_per_share(case_cash, required, row["net_cash_2026"], shares, forever=forever)
    assert abs(as_built - row["excel_value_per_share"]) < 0.01, "the rebuild and Excel disagree"

    # The two fixes, restarting from cash and then from profit
    case_fade = fading_growth(case_cash[2] / case_cash[1] - 1, forever)
    by_cash = scale(case_cash, reported_cash / row["cash_after_equipment_2026"])
    by_profit = scale(case_cash, reported_2026["Operating income"] / row["operating_profit_2026"])
    rows.append({
        "Case": case,
        "Required return": f"{required:.1%}",
        "As built": as_built,
        "Fixed, by cash": value_per_share(by_cash, required, reported_net_cash, reported_shares, case_fade, forever),
        "Fixed, by profit": value_per_share(by_profit, required, reported_net_cash, reported_shares, case_fade, forever),
    })

case_values = pd.DataFrame(rows).set_index("Case")
case_values.round(2)
""")
code("""
fig, ax = plt.subplots(figsize=(9, 4.4))
bars = [("As built", -0.27, "#c9d3db", "Workbook as built"),
        ("Fixed, by cash", 0, "#7fa8c4", "After two fixes, using Apple's 2026 cash"),
        ("Fixed, by profit", 0.27, "#1f5f8b", "After two fixes, using Apple's 2026 profit")]
for column, shift, color, label in bars:
    for i, value in enumerate(case_values[column]):
        ax.barh(i + shift, value, height=0.25, color=color, label=label if i == 0 else None)
        ax.text(value + 4, i + shift, f"${value:,.2f}", va="center", fontsize=9)
ax.axvline(market_price, color="#b3541e", linestyle="--")
ax.text(market_price - 4, -0.62, f"Market price ${market_price:.2f}", color="#b3541e", ha="right", fontsize=10)
ax.set_yticks(range(len(case_values)), ["Cautious case", "Main case", "Hopeful case"])
ax.set_ylim(2.55, -0.85)
ax.set_xlim(0, 420)
ax.set_xticks([])
ax.set_title("My value of one Apple share", loc="left")
ax.spines[["top", "right", "bottom"]].set_visible(False)
ax.legend(frameon=False, loc="upper left", bbox_to_anchor=(0, 0), ncol=1, fontsize=9)
plt.tight_layout()
plt.savefig(REPO / "images" / "value_vs_price.png", dpi=150)
plt.show()
""")
md("""
The two fixes put the main case between $146.47 and $182.23, still well short of $338.40. Only one of the nine bars passes the price: the
hopeful case, restarted from profit. That case needs Services to grow 14% a year and iPhone sales 6% a year to 2029, and growth
that fades slowly after that. It also has buyers accepting a 7.8% return instead of 9.3%.
""")

# ---------------------------------------------------------------- 6
md("""
## 6. What must a buyer believe?

Turn the question round and keep everything else in my main case fixed. How low a return, or how much growth, makes $338.40 fair? I
solve for each by halving the range until the value equals the price.
""")
code("""
def solve(value_at, low, high):
    # value_at must rise as its input rises
    for _ in range(100):
        middle = (low + high) / 2
        if value_at(middle) < market_price:
            low = middle
        else:
            high = middle
    return middle


def value_if_return_falls_by(cut):
    return value_per_share(future_cash, required_return - cut, net_cash, shares)


def fixed_value_if_return_falls_by(cut):
    return value_per_share(profit_scaled_cash, required_return - cut, reported_net_cash, reported_shares, fade)


def low_value_if_return_falls_by(cut):
    return value_per_share(cash_scaled_cash, required_return - cut, reported_net_cash, reported_shares, fade)


def low_value_if_cash_grows(growth):
    return value_per_share(cash_scaled_cash, required_return, reported_net_cash, reported_shares, [growth] * 10)


def value_if_cash_grows(growth):
    return value_per_share(future_cash, required_return, net_cash, shares, [growth] * 10)


def value_if_restarted_cash_grows(growth):
    return value_per_share(profit_scaled_cash, required_return, reported_net_cash, reported_shares, [growth] * 10)


implied_return = required_return - solve(value_if_return_falls_by, 0, 0.065)
implied_return_fixed = required_return - solve(fixed_value_if_return_falls_by, 0, 0.065)
implied_return_low = required_return - solve(low_value_if_return_falls_by, 0, 0.065)
growth_needed = solve(value_if_cash_grows, 0, 0.5)
growth_needed_restarted = solve(value_if_restarted_cash_grows, 0, 0.5)
growth_needed_high = solve(low_value_if_cash_grows, 0, 0.5)

print(f"Return a buyer earns at the market price, on my cash forecast: {implied_return:.2%}")
print(f"The same after both fixes: {implied_return_low:.2%} restarted from cash, {implied_return_fixed:.2%} from profit")
print(f"Or cash must grow {growth_needed:.1%} a year for ten years after 2029")
print(f"Restarted from 2026 results: {growth_needed_high:.1%} from cash, {growth_needed_restarted:.1%} from profit")
print(f"Operating profit grew {history_growth:.1%} a year from 2021 to 2025, and "
      f"{reported_2026['Operating income'] / income.loc['Operating income', '2025'] - 1:.1%} in 2026")
""")
md("""
The return would be between 5.30% and 6.25%, against a safe rate of 4.5%. The growth route needs 14% to 17% a year for ten years, then
2.5%. Apple's operating profit grew faster than that in 2026, but averaged 5.1% over the four years before. A bit of each would
also do it.

## 7. What I conclude

At $338.40, a buyer needs much faster growth than my main case, a lower return than I ask for, or some of both. I would not call the
price wrong. Buyers may see Apple as safe enough to accept less, and my profit forecast has already been too low once.

**Limits**

- The growth, margin and risk inputs are my judgement. The hopeful value is more than three times the cautious one.
- 83% of the value of the business, before its net cash, comes from after 2029.
- Restarting from the 2026 results is a scaling, not a full rebuild, and the answer depends on whether I scale by profit or cash.
- The price is fixed at 28 September 2026.

**Next**, I would rebuild 2027 to 2029 on Apple's reported 2026 statements.
""")
code("""
# Save the figures the README quotes, so a test can compare them
validator = json.loads((REPO / "outputs" / "valuation.json").read_text(encoding="utf-8"))
assert abs(validator["valuation"]["price_per_share"] - main_value) < 1e-6
assert abs(validator["valuation"]["implied_wacc"] - implied_return) < 1e-6

notebook_results = {
    "workbook_sha256": validator["workbook_sha256"],
    "filings": {"matched": int(filed["match"].sum()), "compared": len(filed)},
    "values_per_share": {"no_growth": no_growth_value, "cautious": case_values.loc["Cautious", "As built"], "main": main_value,
                         "restarted_profit": restarted_value, "restarted_cash": restarted_low,
                         "ten_more_years": faded_value, "matched_shares": matched_value,
                         "hopeful": case_values.loc["Hopeful", "As built"],
                         "actual_debt_mix": actual_mix_value},
    "after_both_fixes": {"by_cash": case_values["Fixed, by cash"].to_dict(),
                         "by_profit": case_values["Fixed, by profit"].to_dict()},
    "value_by_beta": beta_values,
    "implied_return": implied_return,
    "implied_return_fixed": implied_return_fixed,
    "implied_return_low": implied_return_low,
    "terminal_share": terminal_share,
    "growth_needed": growth_needed,
    "growth_needed_restarted": growth_needed_restarted,
    "growth_needed_high": growth_needed_high,
    "history_growth": history_growth,
    "growth_2026": reported_2026["Operating income"] / income.loc["Operating income", "2025"] - 1,
    "forecast_2026": forecast_check["My forecast"].to_dict(),
    "reported_2026": forecast_check["Apple reported"].to_dict(),
}
with open(REPO / "outputs" / "notebook_results.json", "w", encoding="utf-8", newline="\\n") as handle:
    json.dump(notebook_results, handle, indent=2)
    handle.write("\\n")
print("Saved outputs/notebook_results.json")
""")

notebook = nbf.v4.new_notebook()
notebook["cells"] = cells
notebook["metadata"] = {"kernelspec": {"display_name": "Python 3", "language": "python", "name": "python3"},
                        "language_info": {"name": "python"}}
for number, cell in enumerate(cells):
    cell["id"] = f"cell-{number:02d}"
nbf.write(notebook, NOTEBOOK)
print(f"wrote {NOTEBOOK.name} with {len(cells)} cells")
