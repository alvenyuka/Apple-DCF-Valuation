"""Write notebooks/01_Guided_Model_Walkthrough.ipynb.

This script is the source of the notebook. Edit it, rebuild, then execute:

    python notebooks/build_notebook.py
    jupyter nbconvert --to notebook --execute notebooks/01_Guided_Model_Walkthrough.ipynb \
        --output 01_Guided_Model_Walkthrough.ipynb --ExecutePreprocessor.timeout=3600

The notebook walks through the Apple workbook one statement at a time, re-adds
each accounting identity by hand, then builds the DCF one step per cell until it
reaches the same value per share as validate_model.py. Every step ends with a
"Check your work" cell whose expected values come from an executed run.
"""
from pathlib import Path

import nbformat as nbf

NOTEBOOK = Path(__file__).resolve().parent / "01_Guided_Model_Walkthrough.ipynb"

cells = []


def md(text):
    """Add a markdown cell."""
    cells.append(nbf.v4.new_markdown_cell(text.strip("\n")))


def code(text):
    """Add a code cell."""
    cells.append(nbf.v4.new_code_cell(text.strip("\n")))


# =====================================================================
# OPENING
# =====================================================================
md("""
# What are Apple's shares worth on its own filings?

**The question.** Apple's shares closed at **$338.40** on 28 Sep 2026. An investment committee deciding
whether that price is reasonable needs a value it can defend, built from the company's own reported numbers,
and it needs to know the arithmetic behind that value is right.

**The data.** One Excel workbook, `Apple/Apple_Financial_Model.xlsx`, committed in this repo. It holds
Apple's three financial statements for fiscal 2021 to 2025, copied from the annual reports (Form 10-K) Apple
files with the US Securities and Exchange Commission, a forecast for fiscal 2026 to 2029, and a valuation.

**What you will build.** You will open the workbook with Python, read each statement into a table, re-add
every total by hand to prove the statements hang together, and then build a discounted cash flow valuation
one small step at a time. At each step you compare your number with the one `validate_model.py` (the
repo's independent checker) reports.

**The finished result.** The Base case values Apple at **$139.50 a share**, against the $338.40 market price.
For the market price to be right, investors must accept a return of about **5.30% a year** on the forecast
cash flows, against the model's 9.34%. And **83%** of the value comes from the years after the forecast ends.

**How the notebook is laid out.**

- **Part 1, Prepare Data:** open the workbook, read the income statement, and tidy it into a clean table.
- **Part 2, The income statement:** re-add each line from the lines above it.
- **Part 3, The balance sheet:** re-add both sides and confirm assets equal liabilities plus equity.
- **Part 4, The cash flow statement:** re-add it and tie it to the balance sheet.
- **Part 5, Build the valuation:** the discount rate, a naive baseline, the free cash flow and the DCF.
- **Part 6, Stress the valuation:** a sensitivity grid, the reverse DCF and the scenarios.
- **Part 7, Communicate Results:** where the value comes from, and what a committee should take from it.

Each step has the same rhythm: one sentence on what to do and why, one concept explained in plain words, one
small code cell, and a **Check your work** cell that stops the notebook if the step went wrong.
""")

# =====================================================================
# PART 1: PREPARE DATA
# =====================================================================
md("""
## Part 1: Prepare Data

Before checking anything, you need the numbers out of Excel and into Python in a form you can add up.
""")

md("""
### Step 1.1: Import the libraries

Load the tools this notebook uses: `pathlib` to find files, `json` to read the validator's results file,
`openpyxl` to open the workbook cell by cell, `pandas` for tables and `matplotlib` for charts.

**Concept: why two Excel readers?** `pandas.read_excel` turns a block of rows into a table in one line,
which suits the statements. `openpyxl` reads one named cell at a time, which suits single inputs such as the
discount rate in cell `B54`. You will use both.
""")
code("""
# Find files in a way that works on Windows, macOS and Linux
from pathlib import Path
# Read and write the JSON results files
import json
# Let Python find validate_model.py in the repo root
import sys

# Open the workbook cell by cell
import openpyxl
# Tables
import pandas as pd
# Charts
import matplotlib.pyplot as plt

# Show the versions, so a reader can reproduce the run
print("pandas", pd.__version__)
print("openpyxl", openpyxl.__version__)
""")
code("""
# Check your work
assert pd.__version__ >= "2", f"this notebook needs pandas 2 or later, found {pd.__version__}"
print("Libraries loaded.")
""")

md("""
### Step 1.2: Find the workbook

The notebook lives in `notebooks/`, and the workbook in `Apple/`. Work out the repo folder from where the
notebook is running, so the same code works from a fresh clone.

**Concept: a relative path.** A path such as `../Apple/...` depends on the folder you start from. Building
it from the repo folder once, at the top, means every later cell can rely on it.
""")
code("""
# The folder the notebook is running in
here = Path.cwd()

# Jupyter starts in notebooks/, so the repo is one level up; a script run from the repo starts there
if here.name == "notebooks":
    REPO = here.parent
else:
    REPO = here

# The workbook, and the results file the validator writes
MODEL_PATH = REPO / "Apple" / "Apple_Financial_Model.xlsx"
VALIDATOR_JSON = REPO / "outputs" / "valuation.json"

print(type(MODEL_PATH))
print("Workbook:", MODEL_PATH.relative_to(REPO).as_posix())
print("Exists:", MODEL_PATH.exists())
""")
code("""
# Check your work
assert MODEL_PATH.exists(), f"workbook not found at {MODEL_PATH}"
assert VALIDATOR_JSON.exists(), "outputs/valuation.json is missing: run python validate_model.py --json"
print("Both files found.")
""")

md("""
### Step 1.3: Open the workbook and list its tabs

Open the file with `openpyxl` and look at the tab names before reading anything.

**Concept: formulas and cached values.** Each cell in an Excel model holds a formula, such as
`=B8+B13`, and Excel stores the last result next to it. `data_only=True` asks for that stored result, which
is what you want to check. It also means Python never recalculates anything: it reads what Excel saved.
""")
code("""
# Open the workbook, reading the values Excel saved rather than the formulas
wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)

print(type(wb))
print(len(wb.sheetnames), "tabs:", wb.sheetnames)
""")
code("""
# Check your work
assert len(wb.sheetnames) == 10, f"expected 10 tabs, got {len(wb.sheetnames)}"
for tab in ["Assumptions", "IS", "BS", "CFS", "DCF", "Validation"]:
    assert tab in wb.sheetnames, f"tab {tab} is missing"
print("All six tabs this notebook uses are present.")
""")

md("""
### Step 1.4: Read the income statement into a table

Read the `IS` tab with a plain `pd.read_excel`. Row 4 of the tab holds the year headings, so `header=3`
(pandas counts from 0). The first 41 rows below the header cover the statement itself; the rows further down
repeat totals by region, which you do not need here.

**Concept: the income statement.** It shows sales and profit over a year: revenue at the top, costs taken
off line by line, net income at the bottom. Apple reports two segments, Products (iPhone, Mac, iPad,
wearables) and Services (the App Store, iCloud, licensing and so on). Source: Apple Form 10-K for fiscal
2025, Item 8.
""")
code("""
# Read the IS tab: row 4 is the header, column A holds the line names
income_raw = pd.read_excel(MODEL_PATH, sheet_name="IS", header=3, index_col=0, nrows=41)

print(type(income_raw))
print("Shape:", income_raw.shape)
income_raw.head(10)
""")
code("""
# Check your work
assert income_raw.shape == (41, 9), f"expected 41 rows and 9 year columns, got {income_raw.shape}"
assert list(income_raw.columns)[0] == "FY2021A", f"first column is {list(income_raw.columns)[0]}"
assert list(income_raw.columns)[-1] == "FY2029E", f"last column is {list(income_raw.columns)[-1]}"
print("Nine years: FY2021A to FY2025A reported, FY2026E to FY2029E forecast.")
""")

md("""
### Step 1.5: Explore what needs tidying

The table is not ready to add up yet. Look at three problems: blank row names, section titles with no
numbers, and row names with leading spaces.

**Concept: tidy data.** A table is easy to work with when each row is one line item, each column one year,
and each cell one number. Anything else (titles, spacers, notes) gets in the way of arithmetic.
""")
code("""
# Rows whose name is blank: spacer rows and the row of dates under the header
blank_names = income_raw.index.isna().sum()

# Rows with a name but no numbers at all: section titles such as REVENUE
no_numbers = income_raw.isna().all(axis=1).sum()

# Names with spaces at the start, such as "  Gross margin %"
padded = 0
for name in income_raw.index:
    if isinstance(name, str) and name != name.strip():
        padded += 1

print("Rows with a blank name:", blank_names)
print("Rows with no numbers:", no_numbers)
print("Names with leading spaces:", padded)
""")
code("""
# Check your work
assert blank_names == 5, f"expected 5 blank-named rows, got {blank_names}"
assert padded == 4, f"expected 4 padded names, got {padded}"
print("Three tidying jobs found.")
""")

md("""
### Step 1.6: Drop the rows with no name

Start with the first problem on its own, and print what changed.
""")
code("""
# Keep only rows whose name is filled in
step_a = income_raw[income_raw.index.notna()]

print("Before:", income_raw.shape, "After:", step_a.shape)
""")
code("""
# Check your work
assert step_a.shape[0] == 36, f"expected 36 rows, got {step_a.shape[0]}"
print("Blank-named rows removed.")
""")

md("""
### Step 1.7: Drop the section titles

Section titles such as `REVENUE` have a name but no numbers. Remove them.
""")
code("""
# Keep rows that hold at least one value
step_b = step_a[step_a.notna().any(axis=1)]

print("Before:", step_a.shape, "After:", step_b.shape)
print(step_b.index[:5].tolist())
""")
code("""
# Check your work
assert "REVENUE" not in step_b.index, "the REVENUE title is still there"
assert step_b.shape[0] == 31, f"expected 31 rows, got {step_b.shape[0]}"
print("Section titles removed.")
""")

md("""
### Step 1.8: Strip the spaces from the names and make every cell a number

`"  Gross margin %"` and `"Gross margin %"` look the same on screen but are different keys to Python.
Strip the spaces, then turn every cell into a number. The growth row has a dash (`-`) in its first year;
`pd.to_numeric(..., errors="coerce")` turns that into a blank (NaN) instead of failing.

**A common trap.** Without this step, adding two rows can fail with
`TypeError: unsupported operand type(s) for +: 'int' and 'str'`, because pandas stored the column as text
(`object`) when it met the dash. Converting to numbers first avoids it.
""")
code("""
# A copy, so the earlier steps stay as they were
step_c = step_b.copy()

# Remove leading and trailing spaces from every row name
clean_names = []
for name in step_c.index:
    clean_names.append(name.strip())
step_c.index = clean_names

# Turn every column into numbers; text such as "-" becomes NaN
for column in step_c.columns:
    step_c[column] = pd.to_numeric(step_c[column], errors="coerce")

print(step_c.dtypes.value_counts())
step_c.head()
""")
code("""
# Check your work
assert "Gross margin %" in step_c.index, "names were not stripped"
assert (step_c.dtypes == "float64").all(), "some columns are still not numbers"
print("Names stripped and every cell is a number.")
""")

md("""
### Step 1.9: Fold the three steps into one function

You will tidy two more statements, so put the three steps into one function, `tidy_statement`, and use it
from now on. Re-run the cells below if you change it.

**Concept: write it once, check it once.** A function used three times is checked three times by the same
assertions, so a slip shows up immediately.
""")
code("""
def tidy_statement(raw):
    \"\"\"Drop blank and title rows, strip the row names and make every cell a number.\"\"\"
    # Keep only rows whose name is filled in
    table = raw[raw.index.notna()]
    # Keep rows that hold at least one value
    table = table[table.notna().any(axis=1)].copy()
    # Remove spaces around each row name
    clean_names = []
    for name in table.index:
        clean_names.append(str(name).strip())
    table.index = clean_names
    # Turn every column into numbers
    for column in table.columns:
        table[column] = pd.to_numeric(table[column], errors="coerce")
    return table


# Tidy the income statement with the function
income = tidy_statement(income_raw)

print(type(income))
print("Shape:", income.shape)
income.head()
""")
code("""
# Check your work: the function gives exactly what the three steps gave
assert income.equals(step_c), "tidy_statement does not match the step-by-step result"
print("tidy_statement reproduces steps 1.6 to 1.8.")
""")

md("""
### Step 1.10: Explore revenue by segment

Before checking any totals, look at what drives the model. Plot Products and Services revenue over the nine
years.
""")
code("""
# The two revenue lines, in billions of dollars (the workbook is in millions)
products = income.loc["Products revenue"] / 1000
services = income.loc["Services revenue"] / 1000

# One line per segment
fig, ax = plt.subplots(figsize=(8, 4))
ax.plot(products.index, products.values, marker="o", label="Products")
ax.plot(services.index, services.values, marker="o", label="Services")
# Mark where the reported years end and the forecast starts
ax.axvline(4.5, color="grey", linestyle="--", linewidth=1)
ax.set_ylabel("Revenue, $bn")
ax.set_title("Apple revenue by segment: reported to FY2025, forecast after")
ax.legend()
plt.xticks(rotation=45)
plt.tight_layout()
plt.show()

# The share of revenue from Services, first and last year
services_share = income.loc["Services revenue"] / income.loc["Total revenue"]
print(f"Services share of revenue: {services_share['FY2021A']:.1%} in FY2021, {services_share['FY2029E']:.1%} in FY2029E")

# The forecast gross margin of each segment, Assumptions tab rows 16 and 17 (FY2029E, column J)
products_margin = wb["Assumptions"]["J16"].value
services_margin = wb["Assumptions"]["J17"].value
print(f"Forecast gross margin: Products {products_margin:.0%}, Services {services_margin:.0%}")
""")
code("""
# Check your work
assert round(services_share["FY2021A"], 3) == 0.187, f"got {services_share['FY2021A']:.4f}"
assert round(services_share["FY2029E"], 3) == 0.320, f"got {services_share['FY2029E']:.4f}"
assert (round(products_margin, 2), round(services_margin, 2)) == (0.37, 0.76), (products_margin, services_margin)
print("Services grows from under a fifth to about a third of revenue.")
""")
md("""
Products revenue is roughly flat, while Services grows every year. Services also earns a much higher gross
margin (76% in the forecast against 37% for Products, on the Assumptions tab), so this shift in mix is what
lifts Apple's margins in the forecast.
""")

# =====================================================================
# PART 2: INCOME STATEMENT
# =====================================================================
md("""
## Part 2: The income statement, line by line

**Concept: an accounting identity.** A rule that must always hold, whatever the business does: for example
gross profit equals revenue minus cost of sales. If an identity fails, the model has an error, however
sensible each number looks. You will re-add each total from the lines above it, for all nine years, and
measure the largest gap.

The workbook rounds to whole millions, so a gap under $1 million counts as a match. That is the same
tolerance `validate_model.py` uses.
""")
code("""
# The tolerance, in millions of dollars, for the workbook's rounding
TOLERANCE = 1.0


def largest_gap(rebuilt, reported):
    \"\"\"The biggest difference, in any year, between a rebuilt total and the reported one.\"\"\"
    difference = rebuilt - reported
    return difference.abs().max()


print("Tolerance:", TOLERANCE, "million dollars")
""")
code("""
# Check your work: the helper finds a known gap
test_gap = largest_gap(pd.Series([10.0, 20.0]), pd.Series([10.0, 23.0]))
assert test_gap == 3.0, f"expected 3.0, got {test_gap}"
print("largest_gap works.")
""")

md("""
### Step 2.1: Rebuild total revenue from its two segments

Add Products and Services revenue and compare with the reported total.
""")
code("""
# Products plus Services, year by year
revenue_rebuilt = income.loc["Products revenue"] + income.loc["Services revenue"]

# How far the rebuilt figure is from the reported total, at worst
gap_revenue = largest_gap(revenue_rebuilt, income.loc["Total revenue"])

print(revenue_rebuilt.head(5))
print("Largest gap:", gap_revenue)
""")
code("""
# Check your work
assert gap_revenue < TOLERANCE, f"revenue does not add up: gap {gap_revenue}"
assert revenue_rebuilt["FY2025A"] == 416161, f"FY2025 revenue is {revenue_rebuilt['FY2025A']}"
print("Revenue = Products + Services in all nine years.")
""")

md("""
### Step 2.2: Rebuild cost of sales

Cost of sales is the direct cost of what Apple sold. Add the two segments' costs.
""")
code("""
# Cost of products plus cost of services
cost_rebuilt = income.loc["Cost of products"] + income.loc["Cost of services"]
gap_cost = largest_gap(cost_rebuilt, income.loc["Total cost of sales"])

print(cost_rebuilt.head(5))
print("Largest gap:", gap_cost)
""")
code("""
# Check your work
assert gap_cost < TOLERANCE, f"cost of sales does not add up: gap {gap_cost}"
print("Cost of sales = cost of products + cost of services.")
""")

md("""
### Step 2.3: Rebuild gross profit

**Concept: gross profit.** What is left of revenue after the direct cost of the goods and services sold,
before any overheads.
""")
code("""
# Revenue minus cost of sales
gross_rebuilt = income.loc["Total revenue"] - income.loc["Total cost of sales"]
gap_gross = largest_gap(gross_rebuilt, income.loc["Gross profit"])

print(gross_rebuilt.head(5))
print("Largest gap:", gap_gross)
""")
code("""
# Check your work
assert gap_gross < TOLERANCE, f"gross profit does not add up: gap {gap_gross}"
print("Gross profit = revenue - cost of sales.")
""")

md("""
### Step 2.4: Rebuild operating expenses

Apple reports two overhead lines: research and development (R&D) and selling, general and administrative
costs (SG&A).
""")
code("""
# R&D plus SG&A
opex_rebuilt = income.loc["Research & development"] + income.loc["Selling, general & administrative"]
gap_opex = largest_gap(opex_rebuilt, income.loc["Total operating expenses"])

print(opex_rebuilt.head(5))
print("Largest gap:", gap_opex)
""")
code("""
# Check your work
assert gap_opex < TOLERANCE, f"operating expenses do not add up: gap {gap_opex}"
print("Operating expenses = R&D + SG&A.")
""")

md("""
### Step 2.5: Rebuild operating income

**Concept: operating income (EBIT).** Profit from the business itself, before interest and tax. The
valuation in Part 5 starts from this line.
""")
code("""
# Gross profit minus operating expenses
operating_rebuilt = income.loc["Gross profit"] - income.loc["Total operating expenses"]
gap_operating = largest_gap(operating_rebuilt, income.loc["Operating income"])

print(operating_rebuilt.head(5))
print("Largest gap:", gap_operating)
""")
code("""
# Check your work
assert gap_operating < TOLERANCE, f"operating income does not add up: gap {gap_operating}"
print("Operating income = gross profit - operating expenses.")
""")

md("""
### Step 2.6: Rebuild pre-tax income

Add the small non-operating line (interest earned less interest paid, and other items).
""")
code("""
# Operating income plus other income or expense
pretax_rebuilt = income.loc["Operating income"] + income.loc["Other income / (expense), net"]
gap_pretax = largest_gap(pretax_rebuilt, income.loc["Pre-tax income"])

print(pretax_rebuilt.head(5))
print("Largest gap:", gap_pretax)
""")
code("""
# Check your work
assert gap_pretax < TOLERANCE, f"pre-tax income does not add up: gap {gap_pretax}"
print("Pre-tax income = operating income + other income.")
""")

md("""
### Step 2.7: Rebuild net income
""")
code("""
# Pre-tax income minus income tax
net_rebuilt = income.loc["Pre-tax income"] - income.loc["Income tax expense"]
gap_net = largest_gap(net_rebuilt, income.loc["NET INCOME"])

print(net_rebuilt.head(5))
print("Largest gap:", gap_net)
""")
code("""
# Check your work
assert gap_net < TOLERANCE, f"net income does not add up: gap {gap_net}"
assert net_rebuilt["FY2025A"] == 112010, f"FY2025 net income is {net_rebuilt['FY2025A']}"
print("Net income = pre-tax income - tax.")
""")

md("""
### Step 2.8: Look at the margins

Margins show how much of each dollar of revenue survives each layer of cost. Plot them over the nine years.
""")
code("""
# Each profit line as a share of revenue
margins = pd.DataFrame({
    "Gross margin": income.loc["Gross profit"] / income.loc["Total revenue"],
    "Operating margin": income.loc["Operating income"] / income.loc["Total revenue"],
    "Net margin": income.loc["NET INCOME"] / income.loc["Total revenue"],
})

# One line per margin
ax = margins.plot(marker="o", figsize=(8, 4), title="Apple margins, reported and forecast")
ax.set_ylabel("Share of revenue")
plt.xticks(range(len(margins.index)), margins.index, rotation=45)
plt.tight_layout()
plt.show()

print(margins.round(3))
""")
code("""
# Check your work
assert round(margins.loc["FY2025A", "Gross margin"], 3) == 0.469, margins.loc["FY2025A", "Gross margin"]
assert round(margins.loc["FY2029E", "Operating margin"], 3) == 0.339, margins.loc["FY2029E", "Operating margin"]
print("Margins computed.")
""")
md("""
Gross margin rises from 41.8% in FY2021 to 49.5% in FY2029E, mostly because Services, the higher-margin
segment, becomes a larger share of sales. The operating margin follows it up to 33.9%.
""")

md("""
### Step 2.9: Run the validator's income-statement checks

You re-added the `IS` tab. `validate_model.py` does the same job on the **Validation** tab, a second copy of
the reported years with a 10-K page reference beside each line. Import it and run its seven
income-statement checks, so you can see the tested code agrees with your hand-built version.

**Concept: why a separate checker?** The workbook's Validation tab shows "ALL CHECKS PASS", but that tick is
computed by the same spreadsheet whose formulas are in question. A program outside Excel is the outside
opinion.
""")
code("""
# Let Python import modules from the repo folder
if str(REPO) not in sys.path:
    sys.path.insert(0, str(REPO))
# The repo's tested validator
import validate_model as vm

# The Validation tab, its year headings and its rows keyed by line name
validation = wb["Validation"]
years = vm.check_year_headers(validation, vm.find_section_headers(validation))
rows = vm.read_rows(validation)

# The seven income-statement identities
is_checks = vm.income_statement_checks(rows, years)
for check in is_checks:
    print("PASS" if check.passed else "FAIL", check.label)
""")
code("""
# Check your work
assert years == ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A"], years
assert len(is_checks) == 7, f"expected 7 checks, got {len(is_checks)}"
for check in is_checks:
    assert check.passed, f"failed: {check.label}"
print("7 of 7 income-statement identities pass on the Validation tab.")
""")

# =====================================================================
# PART 3: BALANCE SHEET
# =====================================================================
md("""
## Part 3: The balance sheet

**Concept: the balance sheet.** What Apple owns (assets) and owes (liabilities) on one day, the fiscal
year-end, with the difference belonging to shareholders (equity). It must always balance:
**assets = liabilities + equity**. In this model nothing forces it to balance (there is no "plug" line that
absorbs a difference), so if it balances, the three statements agree with each other.
""")

md("""
### Step 3.1: Read the balance sheet

On the `BS` tab the row names are in column B and the header is on row 3, so read columns B to K with
`header=2`. Then tidy it with the function from Step 1.9.
""")
code("""
# Read the BS tab: row 3 is the header, column B holds the line names
balance_raw = pd.read_excel(MODEL_PATH, sheet_name="BS", header=2, index_col=0, usecols="B:K")

# The same tidying as the income statement
balance = tidy_statement(balance_raw)

print(type(balance))
print("Raw shape:", balance_raw.shape, "Tidy shape:", balance.shape)
balance.head()
""")
code("""
# Check your work
assert balance.shape == (33, 9), f"expected 33 rows and 9 columns, got {balance.shape}"
print("Balance sheet read and tidied.")
""")

md("""
### Step 3.2: Give the columns the same names as the income statement

The balance sheet labels its years `FY21A`, the income statement `FY2021A`. Use one set of names, so a
calculation that mixes the two statements lines up by year.
""")
code("""
# Map FY21A to FY2021A, and so on, by position
rename_years = {}
for short_name, long_name in zip(balance.columns, income.columns):
    rename_years[short_name] = long_name
balance = balance.rename(columns=rename_years)

print(rename_years)
""")
code("""
# Check your work
assert list(balance.columns) == list(income.columns), "the year columns do not line up"
print("Both statements use the same year names.")
""")

md("""
### Step 3.3: Rebuild total current assets

**Concept: current assets.** Cash and anything expected to turn into cash within a year: marketable
securities, money customers owe (receivables), inventory and so on.
""")
code("""
# The six current-asset lines
current_asset_lines = [
    "Cash & cash equivalents", "Short-term marketable securities", "Accounts receivable, net",
    "Inventory", "Vendor non-trade receivables", "Other current assets",
]

# Add them, year by year
current_assets_rebuilt = balance.loc[current_asset_lines].sum()
gap_current_assets = largest_gap(current_assets_rebuilt, balance.loc["Total Current Assets"])

print(current_assets_rebuilt.head(5))
print("Largest gap:", gap_current_assets)
""")
code("""
# Check your work
assert gap_current_assets < TOLERANCE, f"current assets do not add up: gap {gap_current_assets}"
print("Current assets add up in all nine years.")
""")

md("""
### Step 3.4: Rebuild total assets
""")
code("""
# The three non-current asset lines
non_current_asset_lines = [
    "Property, plant & equipment, net", "Long-term marketable securities", "Other non-current assets",
]
non_current_rebuilt = balance.loc[non_current_asset_lines].sum()

# Total assets = current + non-current
total_assets_rebuilt = balance.loc["Total Current Assets"] + non_current_rebuilt
gap_total_assets = largest_gap(total_assets_rebuilt, balance.loc["TOTAL ASSETS"])

print(total_assets_rebuilt.head(5))
print("Largest gap:", gap_total_assets)
""")
code("""
# Check your work
assert gap_total_assets < TOLERANCE, f"total assets do not add up: gap {gap_total_assets}"
print("Total assets add up.")
""")

md("""
### Step 3.5: Rebuild total liabilities

**Concept: commercial paper and term debt.** Short-term and long-term borrowing. Together they make
Apple's total debt, which you will need again for the valuation.
""")
code("""
# Current liabilities: payables, other, deferred revenue and short-term debt
current_liability_lines = [
    "Accounts payable", "Other current liabilities", "Deferred revenue",
    "Commercial paper", "Current portion of LT debt",
]
current_liabilities_rebuilt = balance.loc[current_liability_lines].sum()
gap_current_liabilities = largest_gap(current_liabilities_rebuilt, balance.loc["Total Current Liabilities"])

# Total liabilities = current + long-term debt + other non-current
total_liabilities_rebuilt = (balance.loc["Total Current Liabilities"]
                             + balance.loc["Long-term debt"]
                             + balance.loc["Other non-current liabilities"])
gap_total_liabilities = largest_gap(total_liabilities_rebuilt, balance.loc["Total Liabilities"])

print("Largest gap, current liabilities:", gap_current_liabilities)
print("Largest gap, total liabilities:", gap_total_liabilities)
""")
code("""
# Check your work
assert gap_current_liabilities < TOLERANCE, f"current liabilities gap {gap_current_liabilities}"
assert gap_total_liabilities < TOLERANCE, f"total liabilities gap {gap_total_liabilities}"
print("Liabilities add up.")
""")

md("""
### Step 3.6: Rebuild shareholders' equity

**Concept: retained earnings below zero.** Apple's retained earnings are negative in most years because it
has paid out more in buybacks and dividends than it has kept. That is a choice about returning cash, not a
sign of losses.
""")
code("""
# Paid-in capital + retained earnings + other comprehensive income
equity_lines = [
    "Common stock & paid-in capital", "Retained earnings", "Accumulated other comp. inc/(loss)",
]
equity_rebuilt = balance.loc[equity_lines].sum()
gap_equity = largest_gap(equity_rebuilt, balance.loc["Total Shareholders' Equity"])

print(equity_rebuilt.head(5))
print("Largest gap:", gap_equity)
""")
code("""
# Check your work
assert gap_equity < TOLERANCE, f"equity does not add up: gap {gap_equity}"
print("Equity adds up.")
""")

md("""
### Step 3.7: Check the identity everything rests on: assets = liabilities + equity

Do it for all nine years, including the four forecast years, where nothing forces the answer.
""")
code("""
# Assets minus (liabilities + equity), year by year
balance_gap = balance.loc["TOTAL ASSETS"] - (balance.loc["Total Liabilities"]
                                             + balance.loc["Total Shareholders' Equity"])

print(balance_gap.round(6))
""")
code("""
# Check your work
assert balance_gap.abs().max() < TOLERANCE, f"the balance sheet does not balance: {balance_gap.abs().max()}"
print("Assets = liabilities + equity in all nine years.")
""")

md("""
### Step 3.8: Run the validator's balance-sheet checks
""")
code("""
# The seven balance-sheet identities, on the Validation tab
bs_checks = vm.balance_sheet_checks(rows, years)
for check in bs_checks:
    print("PASS" if check.passed else "FAIL", check.label)
""")
code("""
# Check your work
assert len(bs_checks) == 7, f"expected 7 checks, got {len(bs_checks)}"
for check in bs_checks:
    assert check.passed, f"failed: {check.label}"
print("7 of 7 balance-sheet identities pass.")
""")

# =====================================================================
# PART 4: CASH FLOW STATEMENT
# =====================================================================
md("""
## Part 4: The cash flow statement, and how it ties to the balance sheet

**Concept: the cash flow statement.** Where cash came from and where it went over the year, in three
sections: operating (running the business), investing (equipment and securities) and financing (debt,
dividends and buybacks). Its last line, ending cash, should equal the cash on the balance sheet. A
three-statement model most often breaks at these ties, not inside one statement.
""")

md("""
### Step 4.1: Read the cash flow statement
""")
code("""
# Read the CFS tab: row 4 is the header; the statement ends at row 30
cash_raw = pd.read_excel(MODEL_PATH, sheet_name="CFS", header=3, index_col=0, nrows=26)

# The same tidying again
cash_flow = tidy_statement(cash_raw)

print(type(cash_flow))
print("Shape:", cash_flow.shape)
cash_flow.head()
""")
code("""
# Check your work
assert cash_flow.shape == (16, 9), f"expected 16 rows and 9 columns, got {cash_flow.shape}"
assert list(cash_flow.columns) == list(income.columns), "the year columns do not line up"
print("Cash flow statement read and tidied.")
""")

md("""
### Step 4.2: Rebuild cash from operations

**Concept: the indirect method.** Start from net income, add back costs that used no cash (depreciation,
share-based pay), then adjust for cash tied up in or released from working capital.
""")
code("""
# Net income + D&A + share-based pay + working-capital changes
operations_rebuilt = (cash_flow.loc["Net income (from IS)"]
                      + cash_flow.loc["Depreciation & amortization"]
                      + cash_flow.loc["Share-based compensation"]
                      + cash_flow.loc["Changes in working capital & other"])
gap_operations = largest_gap(operations_rebuilt, cash_flow.loc["Cash from operating activities"])

print(operations_rebuilt.head(5))
print("Largest gap:", gap_operations)
""")
code("""
# Check your work
assert gap_operations < TOLERANCE, f"cash from operations does not add up: gap {gap_operations}"
print("Cash from operations adds up.")
""")

md("""
### Step 4.3: Rebuild the net change in cash and the ending cash
""")
code("""
# The three sections together
net_change_rebuilt = (cash_flow.loc["Cash from operating activities"]
                      + cash_flow.loc["Cash from investing activities"]
                      + cash_flow.loc["Cash from financing activities"])
gap_net_change = largest_gap(net_change_rebuilt, cash_flow.loc["Net change in cash"])

# Ending cash = beginning cash + net change
ending_rebuilt = cash_flow.loc["Cash & equivalents, beginning"] + cash_flow.loc["Net change in cash"]
gap_ending = largest_gap(ending_rebuilt, cash_flow.loc["Cash & equivalents, ending"])

print("Largest gap, net change:", gap_net_change)
print("Largest gap, ending cash:", gap_ending)
""")
code("""
# Check your work
assert gap_net_change < TOLERANCE, f"net change gap {gap_net_change}"
assert gap_ending < TOLERANCE, f"ending cash gap {gap_ending}"
print("Net change and ending cash add up.")
""")

md("""
### Step 4.4: Tie each year's beginning cash to last year's ending cash

If this breaks, the years are not linked, only placed side by side.
""")
code("""
# Ending cash of each year except the last, and beginning cash of each year except the first
ending_cash = cash_flow.loc["Cash & equivalents, ending"]
beginning_cash = cash_flow.loc["Cash & equivalents, beginning"]

roll_forward_gaps = []
for i in range(len(ending_cash) - 1):
    roll_forward_gaps.append(float(ending_cash.iloc[i] - beginning_cash.iloc[i + 1]))

print(len(roll_forward_gaps), "year pairs; gaps:", roll_forward_gaps)
""")
code("""
# Check your work
assert len(roll_forward_gaps) == 8, f"expected 8 year pairs, got {len(roll_forward_gaps)}"
assert max(abs(gap) for gap in roll_forward_gaps) < TOLERANCE, roll_forward_gaps
print("Every year starts with the cash the previous year ended with.")
""")

md("""
### Step 4.5: Tie ending cash to the balance sheet, and explain the gap

**Concept: restricted cash.** Cash a company holds but cannot freely use, for example cash pledged as
collateral. Under US accounting rules (FASB Accounting Standards Update 2016-18) the cash flow statement
reconciles to cash *including* restricted cash, while the balance-sheet line excludes it. Apple's
statements for fiscal 2021 to 2023 show that difference; from fiscal 2024 the two agree.
""")
code("""
# Ending cash on the cash flow statement minus cash on the balance sheet
cash_tie_gap = cash_flow.loc["Cash & equivalents, ending"] - balance.loc["Cash & cash equivalents"]

print(cash_tie_gap)
""")
code("""
# Check your work: the three reported gaps, and nothing after FY2023
assert list(cash_tie_gap.iloc[:3]) == [989, 1331, 772], list(cash_tie_gap.iloc[:3])
assert cash_tie_gap.iloc[3:].abs().max() < TOLERANCE, cash_tie_gap.iloc[3:]
print("Gaps of 989, 1,331 and 772 million dollars in FY2021 to FY2023 (restricted cash); zero after.")
""")

md("""
### Step 4.6: Run the validator's cash-flow and cross-statement checks

The validator reports the restricted-cash tie as **advisory**: it is printed as a NOTE and does not fail the
run, because the gap comes from how the filing presents cash, not from an arithmetic error.
""")
code("""
# Five cash-flow identities and two ties between statements
cf_checks = vm.cash_flow_checks(rows, years)
tie_checks = vm.cross_statement_checks(rows, years)
for check in cf_checks + tie_checks:
    if check.passed:
        status = "PASS"
    elif check.advisory:
        status = "NOTE"
    else:
        status = "FAIL"
    print(status, check.label)
""")
code("""
# Check your work
assert len(cf_checks) == 5 and len(tie_checks) == 2
for check in cf_checks:
    assert check.passed, f"failed: {check.label}"
assert tie_checks[0].advisory and not tie_checks[0].passed, "the restricted-cash tie should be a NOTE"
assert tie_checks[1].passed, "the roll-forward should pass"
print("5 of 5 cash-flow identities pass; 1 tie passes; 1 advisory NOTE as expected.")
""")

md("""
### Step 4.7: Count the identities, and check the copy against the statements

Add up the hard checks (advisory notes excluded). Then run the step the validator was built around: the
Validation tab is a *copy* of the statements, so every identity above could pass on a copy that no longer
matches the real statements. The transcription check reads the `IS`, `BS` and `CFS` cells each Validation
row was copied from and compares them, year by year.

**Concept: a transcription check.** An early version of the validator passed a workbook whose statements
had all been replaced by the number 1, because it only added up the copy. Comparing the copy with its
source closes that gap.
""")
code("""
# Every identity check from Parts 2 to 4, without the advisory one
identity_checks = []
for check in is_checks + bs_checks + cf_checks + tie_checks:
    if not check.advisory:
        identity_checks.append(check)

# The source cell behind each Validation row comes from the formulas, so open a second copy with formulas
wb_formulas = openpyxl.load_workbook(MODEL_PATH, data_only=False)
links = vm.read_source_links(wb_formulas["Validation"])
transcription_checks = vm.build_transcription_checks(wb, links, years)

identities_passed = 0
for check in identity_checks:
    if check.passed:
        identities_passed += 1
lines_passed = 0
for check in transcription_checks:
    if check.passed:
        lines_passed += 1

print(f"{identities_passed} of {len(identity_checks)} accounting identities matched")
print(f"{lines_passed} of {len(transcription_checks)} line items match their source cells")
""")
code("""
# Check your work
assert (identities_passed, len(identity_checks)) == (20, 20), (identities_passed, len(identity_checks))
assert (lines_passed, len(transcription_checks)) == (56, 56), (lines_passed, len(transcription_checks))
print("20 of 20 identities and 56 of 56 line items, as validate_model.py reports.")
""")

md("""
### Step 4.8: Rebuild the ratios

The `Ratios` tab holds 19 ratios (margins, returns, leverage). The validator rebuilds each from the traced
line items, so a ratio that passes rests on the 10-K figures.
""")
code("""
# The 19 ratio checks
ratio_checks = vm.build_ratio_checks(wb, rows, years)
ratios_passed = 0
for check in ratio_checks:
    if check.passed:
        ratios_passed += 1

print(f"{ratios_passed} of {len(ratio_checks)} ratios rebuilt and matched")
print([check.label for check in ratio_checks[:4]])
""")
code("""
# Check your work
assert (ratios_passed, len(ratio_checks)) == (19, 19), (ratios_passed, len(ratio_checks))
print("19 of 19 ratios match.")
""")
md("""
The statements are now proven to add up and to match their sources. From here on, any disagreement with the
valuation has to be about the assumptions, not the arithmetic.
""")

# =====================================================================
# PART 5: BUILD THE VALUATION
# =====================================================================
md("""
## Part 5: Build the valuation

**Concept: a discounted cash flow (DCF) valuation.** A business is worth the cash it will produce, with
each future year's cash shrunk ("discounted") because a dollar later is worth less than a dollar now. The
rate used to shrink it is the return investors require. Source for the method: Damodaran, *Investment
Valuation* (Wiley, 3rd edition), chapters on free cash flow to the firm.

You will build it in this order: the discount rate, a naive baseline, the free cash flow for each forecast
year, the discounting, the value after the forecast, and finally the value per share.
""")

md("""
### Step 5.1: Read the valuation inputs

The inputs sit on the Assumptions tab. `validate_model.py` names each cell it reads (for example
`RISK_FREE_RATE = "B45"`), so use the same names here.
""")
code("""
# The Assumptions tab
assumptions = wb["Assumptions"]

# Each input, read from the cell the validator names
inputs = {
    "risk-free rate": assumptions[vm.RISK_FREE_RATE].value,
    "equity risk premium": assumptions[vm.EQUITY_RISK_PREMIUM].value,
    "beta": assumptions[vm.BETA].value,
    "pre-tax cost of debt": assumptions[vm.PRE_TAX_COST_OF_DEBT].value,
    "tax rate (for WACC)": assumptions[vm.WACC_TAX_RATE].value,
    "debt share of capital": assumptions[vm.TARGET_DEBT_TO_CAPITAL].value,
    "terminal growth": assumptions[vm.TERMINAL_GROWTH].value,
    "diluted shares (millions)": assumptions[vm.DILUTED_SHARES].value,
    "share price on 28 Sep 2026": assumptions[vm.REFERENCE_PRICE].value,
    "active scenario": assumptions[vm.ACTIVE_SCENARIO].value,
}

pd.Series(inputs, name="value").to_frame()
""")
code("""
# Check your work
assert inputs["active scenario"] == "Base", inputs["active scenario"]
assert inputs["share price on 28 Sep 2026"] == 338.4, inputs["share price on 28 Sep 2026"]
assert inputs["diluted shares (millions)"] == 15004.7, inputs["diluted shares (millions)"]
print("Inputs read for the Base case.")
""")

md("""
### Step 5.2: Cost of equity

**Concept: the capital asset pricing model (CAPM).** The return shareholders require is the risk-free rate
plus a premium for owning shares, scaled by beta, a measure of how much the stock moves with the market
(1.0 = moves with it). Formula: cost of equity = risk-free rate + beta x equity risk premium.
""")
code("""
# 4.5% + 1.1 x 5.0%
cost_of_equity = inputs["risk-free rate"] + inputs["beta"] * inputs["equity risk premium"]

print(type(cost_of_equity))
print(f"Cost of equity: {cost_of_equity:.2%}")
""")
code("""
# Check your work
assert abs(cost_of_equity - 0.10) < 1e-12, cost_of_equity
print("Cost of equity is 10.0%.")
""")

md("""
### Step 5.3: After-tax cost of debt

Interest is tax-deductible, so a 4.0% borrowing rate costs Apple less after tax.
""")
code("""
# 4.0% x (1 - 15%)
after_tax_cost_of_debt = inputs["pre-tax cost of debt"] * (1 - inputs["tax rate (for WACC)"])

print(f"After-tax cost of debt: {after_tax_cost_of_debt:.2%}")
""")
code("""
# Check your work
assert abs(after_tax_cost_of_debt - 0.034) < 1e-12, after_tax_cost_of_debt
print("After-tax cost of debt is 3.4%.")
""")

md("""
### Step 5.4: The discount rate (WACC)

**Concept: weighted average cost of capital (WACC).** The blended return required by everyone who funds
the business, shareholders and lenders, weighted by their share of the capital: here 90% equity and 10%
debt.
""")
code("""
# The weights
debt_weight = inputs["debt share of capital"]
equity_weight = 1 - debt_weight

# 90% x 10.0% + 10% x 3.4%
wacc = equity_weight * cost_of_equity + debt_weight * after_tax_cost_of_debt

print(f"WACC: {wacc:.2%}")
print(f"Workbook's own WACC, cell {vm.WACC_CELL}: {assumptions[vm.WACC_CELL].value:.2%}")
""")
code("""
# Check your work
assert abs(wacc - 0.0934) < 1e-12, wacc
assert abs(wacc - assumptions[vm.WACC_CELL].value) < 1e-9, "your WACC differs from the workbook's"
print("WACC is 9.34%, matching the workbook.")
""")

md("""
### Step 5.5: Net cash at the valuation date

**Concept: net cash.** Cash and marketable securities minus all debt. Apple holds more cash than debt, so
the shareholders own this surplus on top of the business. Use the FY2026E balance sheet: fiscal 2026 ended
on 26 Sep 2026, two days before the valuation date of 28 Sep 2026.
""")
code("""
# The FY2026E column of the balance sheet
fy26 = balance["FY2026E"]

# Cash and both kinds of marketable securities
cash_and_securities = (fy26["Cash & cash equivalents"] + fy26["Short-term marketable securities"]
                       + fy26["Long-term marketable securities"])
# Commercial paper and both kinds of term debt
total_debt = fy26["Commercial paper"] + fy26["Current portion of LT debt"] + fy26["Long-term debt"]
# The surplus
net_cash = cash_and_securities - total_debt

print(f"Cash and securities: {cash_and_securities:,.1f}")
print(f"Total debt:          {total_debt:,.1f}")
print(f"Net cash:            {net_cash:,.1f} million dollars")
""")
code("""
# Check your work
assert abs(net_cash - 41444.788) < 0.01, net_cash
print("Net cash is $41.4bn.")
""")

md("""
### Step 5.6: Free cash flow, part 1: NOPAT

**Concept: unlevered free cash flow.** The cash the business throws off before paying lenders:
NOPAT + depreciation - capital spending - money tied up in working capital. "Unlevered" means it ignores how
the business is financed, which is why it is discounted at the WACC.

**Concept: NOPAT (net operating profit after tax).** Operating income taxed as if the company had no debt.
""")
code("""
# The four forecast years
FORECAST = ["FY2026E", "FY2027E", "FY2028E", "FY2029E"]

# The scenario tax rate for each forecast year, Assumptions row 25, columns G to J
tax_rates = []
for column in vm.STATEMENT_COLUMNS:
    tax_rates.append(assumptions[f"{column}25"].value)

# Operating income x (1 - tax rate), year by year
nopat = []
for year, tax_rate in zip(FORECAST, tax_rates):
    nopat.append(float(income.loc["Operating income", year] * (1 - tax_rate)))

print("Tax rates:", tax_rates)
for year, value in zip(FORECAST, nopat):
    print(f"NOPAT {year}: {value:,.1f}")
""")
code("""
# Check your work
assert len(nopat) == 4
assert abs(nopat[0] - 121294.280) < 0.01, nopat[0]
assert abs(nopat[3] - 146697.260) < 0.01, nopat[3]
print("NOPAT computed for four years.")
""")

md("""
### Step 5.7: Free cash flow, part 2: add depreciation, take off capital spending

Depreciation is a cost on the income statement but uses no cash, so add it back. Capital expenditure
(capex) is cash spent on equipment; the cash flow statement already shows it as a negative number.
""")
code("""
# D&A and capex for the four forecast years, from the cash flow statement
depreciation = cash_flow.loc["Depreciation & amortization", FORECAST]
capex = cash_flow.loc["Capital expenditures", FORECAST]

print(pd.DataFrame({"D&A": depreciation, "Capex": capex}).round(1))
""")
code("""
# Check your work
assert (capex < 0).all(), "capex should be negative (cash going out)"
assert abs(depreciation["FY2029E"] - 14239.897) < 0.01, depreciation["FY2029E"]
print("D&A and capex read; capex is a cash outflow.")
""")

md("""
### Step 5.8: Free cash flow, part 3: the change in working capital, from the balance sheet

**Concept: working capital.** Money tied up in running the business day to day: receivables and inventory
use cash, while bills Apple has not yet paid (payables) and customer prepayments (deferred revenue) supply
it. When assets in this group grow, cash goes out; when liabilities grow, cash comes in.

Build it yourself from the balance sheet for one year first, then all four.
""")
code("""
# The working-capital lines on each side
wc_asset_lines = ["Accounts receivable, net", "Inventory", "Vendor non-trade receivables",
                  "Other current assets", "Other non-current assets"]
wc_liability_lines = ["Accounts payable", "Other current liabilities", "Deferred revenue",
                      "Other non-current liabilities"]

# FY2026E against FY2025A
asset_movement_fy26 = (balance.loc[wc_asset_lines, "FY2026E"] - balance.loc[wc_asset_lines, "FY2025A"]).sum()
liability_movement_fy26 = (balance.loc[wc_liability_lines, "FY2026E"]
                           - balance.loc[wc_liability_lines, "FY2025A"]).sum()
# More assets use cash (minus), more liabilities supply it (plus)
wc_change_fy26 = -asset_movement_fy26 + liability_movement_fy26

print(f"Assets moved by      {asset_movement_fy26:,.1f}")
print(f"Liabilities moved by {liability_movement_fy26:,.1f}")
print(f"Cash from working capital, FY2026E: {wc_change_fy26:,.1f}")
""")
code("""
# Check your work
assert abs(wc_change_fy26 - 18798.509) < 0.01, wc_change_fy26
print("FY2026E working capital released $18.8bn of cash.")
""")

md("""
### Step 5.9: Use the validator's tested function for all four years

`vm.working_capital_change` does exactly what you just did, for every forecast year. Call it and compare its
first year with yours, and all four with the cash flow statement.
""")
code("""
# All four years, from the balance-sheet tab
wc_change = vm.working_capital_change(wb["BS"])

# What the cash flow statement shows
wc_on_cash_flow = cash_flow.loc["Changes in working capital & other", FORECAST]

print("From the balance sheet:  ", [round(value, 1) for value in wc_change])
print("On the cash flow statement:", [round(value, 1) for value in wc_on_cash_flow])
""")
code("""
# Check your work
assert abs(wc_change[0] - wc_change_fy26) < 1e-6, "the tested function differs from your FY2026E figure"
for rebuilt, reported in zip(wc_change, wc_on_cash_flow):
    assert abs(rebuilt - reported) < TOLERANCE, (rebuilt, reported)
print("Working capital agrees with the cash flow statement in all four years.")
""")

md("""
### Step 5.10: Free cash flow, put together
""")
code("""
# NOPAT + D&A + capex (already negative) + working capital, year by year
fcf = []
for i in range(len(FORECAST)):
    fcf.append(float(nopat[i] + depreciation.iloc[i] + capex.iloc[i] + wc_change[i]))

# The DCF tab's own free cash flow, row 13, columns B to E
dcf_tab = wb["DCF"]
fcf_on_dcf_tab = []
for column in vm.DCF_COLUMNS:
    fcf_on_dcf_tab.append(dcf_tab[f"{column}13"].value)

# Side by side
fcf_table = pd.DataFrame({"your FCF": fcf, "DCF tab": fcf_on_dcf_tab}, index=FORECAST)
fcf_table.round(1)
""")
code("""
# Check your work
assert (fcf_table["your FCF"] - fcf_table["DCF tab"]).abs().max() < TOLERANCE, fcf_table
assert abs(fcf[3] - 148534.135) < 0.01, fcf[3]
print("Free cash flow matches the DCF tab in all four years.")
""")

md("""
### Step 5.11: A naive baseline

Before the full DCF, set a simple yardstick, so you can see what the more careful build adds.

**Baseline:** treat FY2027E's free cash flow (the first full year after the valuation date) as if it
continued at the same level forever, with no growth, and discount it at the WACC.

**Concept: a perpetuity.** A cash flow C paid every year forever is worth C / r today, at discount rate r.
""")
code("""
# No-growth perpetuity on FY2027E cash flow, plus net cash
baseline_business_value = fcf[1] / wacc
baseline_price = (baseline_business_value + net_cash) / inputs["diluted shares (millions)"]

print(f"Baseline value of the business: {baseline_business_value:,.0f} million dollars")
print(f"Baseline value per share: ${baseline_price:,.2f} against a price of ${inputs['share price on 28 Sep 2026']:,.2f}")
""")
code("""
# Check your work
assert abs(baseline_price - 95.94) < 0.01, baseline_price
print("Baseline set.")
""")
md("""
Even with no growth at all, Apple's cash flow supports a value in the region of $96 a share. The question
for the rest of Part 5 is how much growth adds.
""")

md("""
### Step 5.12: How far away is each cash flow?

Count the years from the valuation date (28 Sep 2026) to each fiscal year-end.

**Concept: a cash flow already received.** FY2026 ended two days *before* the valuation date, so its period
is negative. That cash is already in the bank, counted in net cash (Step 5.5), so it must not be discounted
and counted again.
""")
code("""
# The valuation date, and each forecast year-end from the DCF tab, row 14
valuation_date = assumptions[vm.VALUATION_DATE].value
periods = []
for column in vm.DCF_COLUMNS:
    year_end = dcf_tab[f"{column}14"].value
    periods.append((year_end - valuation_date).days / 365.25)

print("Valuation date:", valuation_date.date())
print("Years to each year-end:", [round(t, 4) for t in periods])
""")
code("""
# Check your work
assert periods[0] < 0, "FY2026E should end before the valuation date"
assert abs(periods[3] - 3.0034) < 0.0001, periods[3]
print("FY2026E is excluded; FY2029E is 3.0 years away.")
""")

md("""
### Step 5.13: Discount each forecast year

**Concept: a discount factor.** 1 / (1 + WACC) to the power of the years. At 9.34%, a dollar three years
away is worth about 76 cents today.
""")
code("""
# Discount factor and present value of each year that ends after the valuation date
discount_factors = []
present_values = []
for cash, t in zip(fcf, periods):
    if t > 0:
        factor = 1 / (1 + wacc) ** t
    else:
        factor = 0.0
    discount_factors.append(factor)
    present_values.append(float(cash * factor))

# Their sum
pv_forecast = sum(present_values)

for year, factor, value in zip(FORECAST, discount_factors, present_values):
    print(f"{year}: discount factor {factor:.4f}, present value {value:,.1f}")
print(f"Sum: {pv_forecast:,.1f} million dollars")
""")
code("""
# Check your work
assert present_values[0] == 0.0, "FY2026E must not be discounted"
assert round(discount_factors[3], 2) == 0.76, discount_factors[3]
assert abs(pv_forecast - dcf_tab["B20"].value) < TOLERANCE, (pv_forecast, dcf_tab["B20"].value)
print("The sum of the discounted cash flows matches the DCF tab.")
""")

md("""
### Step 5.14: The terminal value

The forecast stops after FY2029E, but Apple does not. Value everything after it in one number.

**Concept: the Gordon growth formula.** If cash flow grows at a steady rate g forever, its value one year
before the next payment is C x (1 + g) / (WACC - g). It is valued at the FY2029E year-end and then
discounted back like any other cash flow. Source: Damodaran, *Investment Valuation*, on stable-growth
models.
""")
code("""
# Next year's cash flow, valued as a growing perpetuity at the FY2029E year-end
growth = inputs["terminal growth"]
terminal_value_at_2029 = fcf[3] * (1 + growth) / (wacc - growth)

# Brought back to the valuation date
pv_terminal = terminal_value_at_2029 / (1 + wacc) ** periods[3]

print(f"Terminal value at FY2029E year-end: {terminal_value_at_2029:,.1f}")
print(f"Discounted to today:               {pv_terminal:,.1f}")
""")
code("""
# Check your work
assert abs(pv_terminal - dcf_tab["B21"].value) < TOLERANCE, (pv_terminal, dcf_tab["B21"].value)
print("The terminal value matches the DCF tab.")
""")

md("""
### Step 5.15: Enterprise value, and how much of it is the terminal value

**Concept: enterprise value.** The value of the whole business, to lenders and shareholders together.
""")
code("""
# Forecast years plus the terminal value
enterprise_value = pv_forecast + pv_terminal

# The share that rests on the years after FY2029E
terminal_share = pv_terminal / enterprise_value

print(f"Enterprise value: ${enterprise_value / 1e6:,.2f}tn")
print(f"Terminal value share: {terminal_share:.0%}")
""")
code("""
# Check your work
assert abs(enterprise_value - dcf_tab["B22"].value) < TOLERANCE, enterprise_value
assert round(terminal_share, 2) == 0.83, terminal_share
print("Enterprise value $2.05tn, 83% of it from the terminal value.")
""")

md("""
### Step 5.16: Equity value and value per share

**Concept: equity value.** What belongs to shareholders: enterprise value plus net cash (Apple has more cash
than debt). Divide by the diluted share count (shares including options that will become shares) to get the
value per share.
""")
code("""
# Business plus net cash
equity_value = enterprise_value + net_cash
# Per share
price = equity_value / inputs["diluted shares (millions)"]

print(f"Equity value: ${equity_value / 1e6:,.2f}tn")
print(f"Value per share: ${price:,.2f}")
print(f"DCF tab, cell B26: ${dcf_tab['B26'].value:,.2f}")
""")
code("""
# Check your work
assert abs(price - dcf_tab["B26"].value) < 0.01, (price, dcf_tab["B26"].value)
assert f"{price:,.2f}" == "139.50", price
print("Value per share is $139.50, matching the workbook.")
""")

md("""
### Step 5.17: Evaluate the result against the market and the baseline
""")
code("""
# The market price and what it implies for the whole company
market_price = inputs["share price on 28 Sep 2026"]
market_value = market_price * inputs["diluted shares (millions)"]
upside = price / market_price - 1

# A small comparison table
comparison = pd.DataFrame({
    "value per share": [baseline_price, price, market_price],
}, index=["Baseline (no growth)", "DCF, Base case", "Market price"])

print(f"DCF against the market: {upside:.1%}")
print(f"Market value ${market_value / 1e6:,.2f}tn against equity value ${equity_value / 1e6:,.2f}tn: "
      f"a gap of ${(market_value - equity_value) / 1e6:,.2f}tn")
comparison.round(2)
""")
code("""
# Check your work
assert round(upside, 3) == -0.588, upside
assert f"{(market_value - equity_value) / 1e6:,.2f}" == "2.98", market_value - equity_value
print("The Base case sits 58.8% below the market price.")
""")
md("""
Growth at the model's rates lifts the value from the baseline's $96 or so to $139.50, but the market price
is still more than twice that. The market is paying about $2.98tn more than the Base case supports.
""")

md("""
### Step 5.18: Run the validator's valuation checks

`vm.build_dcf_checks` rebuilds 23 valuation figures, including the ones you built above, and compares each
with the workbook.
""")
code("""
# The 23 valuation checks, and the validator's own summary figures
dcf_checks, validator_dcf = vm.build_dcf_checks(wb)
valuation_passed = 0
for check in dcf_checks:
    if check.passed:
        valuation_passed += 1

print(f"{valuation_passed} of {len(dcf_checks)} valuation figures rebuilt and matched")
print(f"Validator's price: ${validator_dcf['price']:,.2f}; yours: ${price:,.2f}")
""")
code("""
# Check your work
assert (valuation_passed, len(dcf_checks)) == (23, 23), (valuation_passed, len(dcf_checks))
assert abs(validator_dcf["price"] - price) < 1e-9, "your price differs from the validator's"
print("23 of 23, and your build gives the validator's price to the cent.")
""")

# =====================================================================
# PART 6: STRESS THE VALUATION
# =====================================================================
md("""
## Part 6: Stress the valuation

A single number hides how fragile it is. Here you move the two inputs that matter most, the discount rate
and terminal growth, and then turn the question round: what discount rate does the market price imply?
""")

md("""
### Step 6.1: Use the tested pricing function

`vm._dcf_price` packs Steps 5.13 to 5.16 into one function of WACC and growth. Confirm it gives your price
before using it for many combinations.
""")
code("""
# The tested function, with the Base inputs
shares = inputs["diluted shares (millions)"]
check_price = vm._dcf_price(fcf, periods, wacc, growth, net_cash, shares)

print(f"Function: ${check_price:,.2f}   Your build: ${price:,.2f}")
""")
code("""
# Check your work
assert abs(check_price - price) < 1e-9, (check_price, price)
print("The function reproduces your step-by-step price.")
""")

md("""
### Step 6.2: A sensitivity grid

**Concept: a sensitivity grid.** The value recomputed for each pair of assumptions, so a reader sees how far
the answer moves. Use WACC 1 point either side of 9.34%, and growth 1 point either side of 2.5%, in half-point
steps, as the workbook's own grid does.
""")
code("""
# Half-point steps either side of the Base inputs
steps = [-0.01, -0.005, 0.0, 0.005, 0.01]

# One row per WACC, one column per growth rate
grid_rows = {}
for wacc_step in steps:
    row = {}
    for growth_step in steps:
        row[f"g {growth + growth_step:.1%}"] = vm._dcf_price(
            fcf, periods, wacc + wacc_step, growth + growth_step, net_cash, shares)
    grid_rows[f"WACC {wacc + wacc_step:.2%}"] = row
grid = pd.DataFrame(grid_rows).T

grid.round(2)
""")
code("""
# Check your work: centre cell, and every cell against the workbook's grid (DCF tab B34:F38)
assert abs(grid.iloc[2, 2] - price) < 1e-9, grid.iloc[2, 2]
workbook_columns = ["B", "C", "D", "E", "F"]
for i in range(5):
    for j in range(5):
        workbook_value = dcf_tab[f"{workbook_columns[j]}{34 + i}"].value
        assert abs(grid.iloc[i, j] - workbook_value) < 0.01, (i, j, grid.iloc[i, j], workbook_value)
print("All 25 cells match the workbook's grid.")
""")

md("""
### Step 6.3: The range a committee would quote

Half a point either way on both inputs gives the range used on the football-field chart in the README.
""")
code("""
# Higher WACC with lower growth gives the low end; the reverse gives the high end
low_end = grid.iloc[3, 1]
high_end = grid.iloc[1, 3]

print(f"DCF range: ${low_end:,.2f} to ${high_end:,.2f}, mid-point ${price:,.2f}")
""")
code("""
# Check your work
assert f"{low_end:,.2f}" == "123.00" and f"{high_end:,.2f}" == "161.64", (low_end, high_end)
print("Range $123.00 to $161.64.")
""")

md("""
### Step 6.4: Plot value against the discount rate

Draw the value per share for discount rates from 5% to 11%, with the market price as a line.
""")
code("""
# Discount rates from 5.0% to 11.0% in quarter-point steps
wacc_values = []
prices_at_wacc = []
rate = 0.05
while rate <= 0.11 + 1e-9:
    wacc_values.append(rate)
    prices_at_wacc.append(vm._dcf_price(fcf, periods, rate, growth, net_cash, shares))
    rate += 0.0025

# The curve, the market price, and the Base point
fig, ax = plt.subplots(figsize=(8, 4))
ax.plot([value * 100 for value in wacc_values], prices_at_wacc, label="DCF value per share")
ax.axhline(market_price, color="red", linestyle="--", label=f"Market price ${market_price:,.2f}")
ax.scatter([wacc * 100], [price], color="black", zorder=3, label=f"Base: {wacc:.2%}, ${price:,.2f}")
ax.set_xlabel("Discount rate (WACC), %")
ax.set_ylabel("Value per share, $")
ax.set_title("Apple: value per share against the discount rate (terminal growth 2.5%)")
ax.legend()
plt.tight_layout()
plt.show()

print(len(wacc_values), "discount rates plotted")
""")
code("""
# Check your work
assert len(wacc_values) == 25, len(wacc_values)
assert prices_at_wacc[0] > market_price > prices_at_wacc[-1], "the market price should cross the curve"
print("The market price crosses the curve between 5% and 11%.")
""")
md("""
The curve crosses the market price at a discount rate well below the model's 9.34%. The next step finds
exactly where.
""")

md("""
### Step 6.5: The reverse DCF, by trial first

**Concept: a reverse DCF.** Instead of asking what the shares are worth at a given discount rate, ask what
discount rate makes the same cash flows worth the market price. A lower rate means investors accept a
lower return. Try a few rates by hand first.
""")
code("""
# A few trial rates, and the price each gives
trial_rates = [0.0934, 0.08, 0.07, 0.06, 0.055, 0.0525]
for trial_rate in trial_rates:
    trial_price = vm._dcf_price(fcf, periods, trial_rate, growth, net_cash, shares)
    print(f"WACC {trial_rate:.2%}: ${trial_price:,.2f}")
""")
code("""
# Check your work: 5.5% gives less than the market price, 5.25% gives more
price_at_550 = vm._dcf_price(fcf, periods, 0.055, growth, net_cash, shares)
price_at_525 = vm._dcf_price(fcf, periods, 0.0525, growth, net_cash, shares)
assert price_at_550 < market_price < price_at_525, (price_at_550, price_at_525)
print("The answer lies between 5.25% and 5.5%.")
""")

md("""
### Step 6.6: The reverse DCF, solved

`vm.solve_implied_wacc` does the trial-and-error properly, by bisection: it halves the gap between a rate
that gives too high a price and one that gives too low a price, 200 times.
""")
code("""
# The rate at which the DCF equals $338.40
implied_wacc = vm.solve_implied_wacc(fcf, periods, growth, net_cash, shares, market_price)
price_at_implied = vm._dcf_price(fcf, periods, implied_wacc, growth, net_cash, shares)

print(f"Implied WACC: {implied_wacc:.2%}  (model: {wacc:.2%})")
print(f"That is {implied_wacc - inputs['risk-free rate']:.2%} above the model's {inputs['risk-free rate']:.1%} risk-free rate")
print(f"Price at that rate: ${price_at_implied:,.2f}")
""")
code("""
# Check your work
assert f"{implied_wacc:.2%}" == "5.30%", implied_wacc
assert f"{implied_wacc - inputs['risk-free rate']:.2%}" == "0.80%", implied_wacc - inputs["risk-free rate"]
assert abs(price_at_implied - market_price) < 1e-6, price_at_implied
print("The market price implies a 5.30% discount rate.")
""")

md("""
### Step 6.7: The Bear and Bull scenarios

**Concept: scenarios.** The workbook holds three sets of forecast assumptions (Bear, Base and Bull:
cautious, central and optimistic) chosen by one cell, `B62` on the Assumptions tab. The Bear and Bull values
were recorded with each scenario active; Python cannot recalculate the workbook, so they are read as
recorded, not rebuilt.
""")
code("""
# The recorded values on the DCF tab, row 68
scenario_prices = pd.Series({
    "Bear": dcf_tab["B68"].value,
    "Base": price,
    "Bull": dcf_tab["D68"].value,
})

# One bar per scenario, with the market price as a line
ax = scenario_prices.plot(kind="bar", figsize=(6, 4), color=["#b0b0b0", "#4c72b0", "#b0b0b0"], rot=0)
ax.axhline(market_price, color="red", linestyle="--", label=f"Market price ${market_price:,.2f}")
ax.set_ylabel("Value per share, $")
ax.set_title("Value per share by scenario")
ax.legend()
plt.tight_layout()
plt.show()

print(scenario_prices.round(2))
""")
code("""
# Check your work
assert scenario_prices["Bear"] == 75.86 and scenario_prices["Bull"] == 265.54, scenario_prices
assert scenario_prices["Bull"] < market_price, "the Bull case should still be below the market"
print("Even the Bull case, $265.54, is below the market price.")
""")

# =====================================================================
# PART 7: COMMUNICATE RESULTS
# =====================================================================
md("""
## Part 7: Communicate Results
""")

md("""
### Step 7.1: Where the value per share comes from

Split the $139.50 into its parts: each forecast year's discounted cash, the terminal value and net cash. A
horizontal bar chart shows at a glance which part carries the value.
""")
code("""
# Each part, per share
parts = {}
for year, value in zip(FORECAST, present_values):
    if value > 0:
        parts[f"Cash flow {year}"] = value / shares
parts["Terminal value (after FY2029E)"] = pv_terminal / shares
parts["Net cash"] = net_cash / shares
parts_per_share = pd.Series(parts).sort_values()

# Horizontal bars, largest at the top
ax = parts_per_share.plot(kind="barh", figsize=(8, 3.5), color="#4c72b0")
ax.set_xlabel("Dollars per share")
ax.set_title(f"What makes up the ${price:,.2f} Base-case value")
plt.tight_layout()
plt.show()

print(parts_per_share.round(2))
print(f"Total: ${parts_per_share.sum():,.2f}")
""")
code("""
# Check your work
assert abs(parts_per_share.sum() - price) < 1e-9, parts_per_share.sum()
assert parts_per_share.idxmax() == "Terminal value (after FY2029E)", parts_per_share.idxmax()
print("The parts add up to the value per share, and the terminal value is the largest.")
""")

md("""
### Step 7.2: Compare every figure with the validator's results file

`python validate_model.py --json` writes the validator's figures to `outputs/valuation.json`. Compare each
figure this notebook built with the matching figure in that file.
""")
code("""
# The validator's results
with open(VALIDATOR_JSON, encoding="utf-8") as handle:
    validator = json.load(handle)
validator_valuation = validator["valuation"]

# This notebook's figures, under the same names
notebook_valuation = {
    "cost_of_equity": cost_of_equity,
    "after_tax_cost_of_debt": after_tax_cost_of_debt,
    "debt_weight": debt_weight,
    "wacc": wacc,
    "terminal_growth": growth,
    "pv_forecast_cash_flows": pv_forecast,
    "pv_terminal_value": pv_terminal,
    "enterprise_value": enterprise_value,
    "terminal_value_share": terminal_share,
    "net_cash": net_cash,
    "equity_value": equity_value,
    "diluted_shares": shares,
    "price_per_share": price,
    "reference_price": market_price,
    "upside": upside,
    "market_value": market_value,
    "market_minus_equity_value": market_value - equity_value,
    "implied_wacc": implied_wacc,
    "sensitivity_low_wacc_up_50bp_g_down_50bp": low_end,
    "sensitivity_high_wacc_down_50bp_g_up_50bp": high_end,
    "bear_price_recorded": scenario_prices["Bear"],
    "bull_price_recorded": scenario_prices["Bull"],
}

# Side by side
side_by_side = pd.DataFrame({
    "notebook": pd.Series(notebook_valuation),
    "validator": pd.Series(validator_valuation).drop("valuation_date"),
})
side_by_side["difference"] = side_by_side["notebook"] - side_by_side["validator"]
side_by_side
""")
code("""
# Check your work: every figure agrees to within a billionth of its size
for name, value in notebook_valuation.items():
    expected = validator_valuation[name]
    assert abs(value - expected) <= 1e-9 * max(1.0, abs(expected)), (name, value, expected)
assert len(notebook_valuation) == len(validator_valuation) - 1, "a validator figure is not compared"
for mine, theirs in zip(fcf, validator["forecast"]):
    assert abs(mine - theirs["unlevered_fcf"]) < 1e-6, (mine, theirs)
print(f"All {len(notebook_valuation)} valuation figures and four cash flows equal the validator's.")
""")

md("""
### Step 7.3: Save this notebook's results

Write the figures to `outputs/notebook_results.json`, so a test can confirm the notebook and the validator
still agree without running the notebook.
""")
code("""
# The figures, the check counts and the baseline (which only this notebook computes)
notebook_results = {
    "notebook": "notebooks/01_Guided_Model_Walkthrough.ipynb",
    "workbook_sha256": vm.file_sha256(MODEL_PATH),
    "checks": {
        "accounting_identities": {"passed": identities_passed, "total": len(identity_checks)},
        "line_items_traced": {"passed": lines_passed, "total": len(transcription_checks)},
        "valuation_figures": {"passed": valuation_passed, "total": len(dcf_checks)},
        "ratios": {"passed": ratios_passed, "total": len(ratio_checks)},
    },
    "valuation": notebook_valuation,
    "unlevered_fcf": dict(zip(FORECAST, fcf)),
    "notebook_only": {"baseline_no_growth_price": baseline_price},
}

# Write it next to the validator's file
NOTEBOOK_JSON = REPO / "outputs" / "notebook_results.json"
with open(NOTEBOOK_JSON, "w", encoding="utf-8", newline="\\n") as handle:
    json.dump(notebook_results, handle, indent=2)
    handle.write("\\n")

print("Wrote", NOTEBOOK_JSON.relative_to(REPO).as_posix())
print(json.dumps(notebook_results["checks"]))
""")
code("""
# Check your work
saved = json.loads(NOTEBOOK_JSON.read_text(encoding="utf-8"))
assert saved["workbook_sha256"] == validator["workbook_sha256"], "the notebook read a different workbook"
for group in saved["checks"]:
    assert saved["checks"][group] == validator["checks"][group], (group, saved["checks"][group])
print("Saved, and the check counts equal the validator's.")
""")

md("""
### Step 7.4: What an investment committee should take from this

1. **On Apple's own filings and the Base assumptions, the shares are worth about $139.50, against a market
   price of $338.40**, 58.8% lower. Even the optimistic Bull case ($265.54) is below the market price.
2. **The market price is a bet on a lower required return.** It works only if investors accept about
   **5.30% a year** on these cash flows, against the 9.34% the model asks. A committee approving the stock at
   $338.40 is in effect saying Apple's shares deserve a return only about 0.80 points above the model's 4.5%
   risk-free rate.
3. **The argument is about the long run, not next year.** 83% of the value comes from the years after
   FY2029E, so the discount rate and long-run growth move the answer far more than any one year's iPhone
   sales: half a point on both gives a range of $123.00 to $161.64.
4. **The arithmetic is not in question.** 20 of 20 accounting identities, 56 of 56 line items, 23 of 23
   valuation figures and 19 of 19 ratios were rebuilt outside Excel and matched. Disagreement should be about
   the assumptions, which are all on one tab.

**The decision this supports:** do not buy on the strength of this model. Anyone who holds the shares should
be able to say why a return of about 5.3% is enough for Apple's risk.
""")

md("""
## What you built

- Read three financial statements out of an Excel workbook with `pandas`, and tidied them with one function.
- Re-added every total by hand: 7 income-statement, 7 balance-sheet and 5 cash-flow identities, and the ties
  between the statements, including a restricted-cash gap you could explain.
- Confirmed with the repo's tested validator that the copy of the statements matches its sources.
- Built a DCF one step at a time: CAPM, WACC, NOPAT, working capital from the balance sheet, free cash flow,
  discounting from the valuation date, a Gordon terminal value, enterprise and equity value.
- Set a no-growth baseline, stressed the result with a sensitivity grid, and solved the reverse DCF.
- Matched every figure to `outputs/valuation.json` and saved your own results file.

## Limitations

- **One company, one set of assumptions.** The forecast drivers (growth, margins, tax rate, beta, terminal
  growth) are judgement calls from the filings, set on the Assumptions tab.
- **Bear and Bull are recorded, not rebuilt.** Python reads the values Excel saved; it does not recalculate
  the workbook, so the other scenarios cannot be re-derived here.
- **The share price is fixed at the 28 Sep 2026 close** and is not refreshed.
- **The tornado chart and the growth-by-margin grid** on the DCF tab use a simpler one-stage build and are not
  checked, here or by the validator.

## Next steps

- Recalculate the Bear and Bull cases in Excel and record each scenario's figures, so they can be checked too.
- Add the fiscal 2026 first-quarter statements (already in `Apple/Source_filings/`) to the historical years.
- Compare the 9.34% WACC with market-implied measures (for example the earnings yield) to judge whether the
  5.30% the market implies is unusual for a company of Apple's size.
""")

nb = nbf.v4.new_notebook()
nb["cells"] = cells
nb["metadata"] = {"kernelspec": {"display_name": "Python 3", "language": "python", "name": "python3"},
                  "language_info": {"name": "python"}}
with open(NOTEBOOK, "w", encoding="utf-8") as handle:
    nbf.write(nb, handle)
print(f"wrote {NOTEBOOK.name} with {len(cells)} cells")
