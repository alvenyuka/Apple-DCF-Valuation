# Technical notes: Apple Valuation Model

The full write-up, with every step, table and caveat. The short version is the [README](../README.md).

Apple's shares are valued here in an Excel workbook built from the company's own annual reports, and a separate Python program re-checks the workbook's arithmetic outside Excel.

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](../LICENSE)
[![models validated](https://github.com/alvenyuka/Apple-DCF-Valuation/actions/workflows/ci.yml/badge.svg)](https://github.com/alvenyuka/Apple-DCF-Valuation/actions/workflows/ci.yml)

![Table of valuation ranges per share by method. The main DCF runs from $123.00 to $161.64 with a mid-point of $139.50, against a current share price of $338.40](../images/apple_football_field.png)

## What this project does

Someone deciding whether a share price is reasonable (an investor, or a credit committee lending to the company) needs a value they can defend and the assumptions behind it. A spreadsheet that reports "all checks pass" is no proof on its own: the tick is computed by the same formulas it is meant to check. A wrong formula shows a tick just as confidently as a right one.

So I built a model of Apple and a separate Python program that checks it without using the workbook's formulas. Between them they answer three questions an investor would ask.

Data: Apple's annual reports (10-K filings) from the US Securities and Exchange Commission, fiscal 2021 to 2025, plus Apple investor-relations press releases for sales by segment. The market price is $338.40, the close on 28 Sep 2026.

## The questions and what I found

**1. What are Apple's shares worth on its filings and my forecast assumptions?** **$139.50 a share** in the Base case, against the market price of $338.40. Bear, Base and Bull are three sets of forecast assumptions (cautious, central and optimistic) that one cell switches between. The Bear and Bull cases give $75.86 and $265.54, so even the Bull case is below the market price. Steps 1 to 5.

**2. What would have to be true for the market price to be right?** Investors would have to accept a return of about **5.30% a year** on Apple's forecast cash flows. The model itself discounts those cash flows (shrinks later cash to today's value) at 9.34%, its WACC, the blended return that shareholders and lenders require. The 5.30% comes from a "reverse" calculation: instead of asking what the shares are worth, it asks what discount rate makes the same cash flows worth $338.40. Step 6.

**3. Is the workbook's arithmetic right?** For the Base case, yes. The validator re-derived every check it runs and all of them matched, apart from one explained difference, and the test suite passes (28 tests), including tests that break the workbook on purpose to prove the validator notices. It checks arithmetic and transcription, not judgement: the Bear and Bull values, the tornado chart and the growth grid are not re-derived, and the assumptions are mine (Limits). Steps 7 to 9.

| Apple, Base case | Value |
|---|---:|
| Enterprise value (value of the whole business) | $2.05tn |
| Net cash at the end of fiscal 2026 (cash and marketable securities minus debt) | $41.4bn |
| Equity value (what belongs to shareholders) | $2.09tn |
| Value per share | **$139.50** |
| Market value at $338.40 a share | $5.08tn |
| Gap between market value and the Base case | $2.98tn |
| Share of the value that comes from the terminal value | 83% |

| What the validator checked | Result |
|---|---:|
| Accounting identities re-added outside Excel | 20 of 20 |
| Historical line items traced back to the statement cell they were copied from | 56 of 56 |
| Valuation figures rebuilt from the forecast statements and inputs | 23 of 23 |
| Ratios rebuilt from the traced line items, every year | 19 of 19 |

The figures above are printed by `python validate_model.py`, and `python validate_model.py --json` also writes them, unrounded, to [`outputs/valuation.json`](../outputs/valuation.json). The terminal value is the value placed on all cash flows after the forecast ends, so with 83% of the value resting on it, the discount rate matters more than any single forecast year.

## Choices I made

Each line is a decision I made, the option I turned down, and why.

- **A separate Python validator, not the workbook's own check tab.** A tick computed by the formulas it checks proves nothing, so `validate_model.py` recomputes from the saved values outside Excel.
- **Stated drivers and a minimum-cash rule, not a balance-sheet line forced to balance.** A review found long-term securities acting as a plug, so the balance check could not fail. With the plug gone, an error shows up instead of being absorbed.
- **A reverse DCF beside the DCF, not one value alone.** It solves for the discount rate at which my cash-flow forecast gives the market price, which shows how demanding that price is without relying on my own discount rate.
- **Tests that break the model, not only tests on a correct one.** My first validator passed a model whose statements were all ones, so each fault-injection test damages one thing and checks it is caught.
- **Cached values edited inside the file, not saved through openpyxl.** Saving through openpyxl throws away every stored formula result, and the tests would fail for the wrong reason.

## How I built it

The notebook `notebooks/01_Guided_Model_Walkthrough.ipynb` follows the same steps with every output shown: [open it in nbviewer](https://nbviewer.org/github/alvenyuka/Apple-DCF-Valuation/blob/main/notebooks/01_Guided_Model_Walkthrough.ipynb).

1. **Copy the historical statements from the filings.** The workbook, `Apple/Apple_Financial_Model.xlsx`, holds three statements for fiscal 2021 to 2025: the **income statement** (sales and profit over a year), the **balance sheet** (what Apple owns and owes on one day) and the **cash flow statement** (where cash came from and went). Each historical line cites the 10-K page it came from. `Apple/Source_filings/` holds the fiscal 2025 10-K and the fourth-quarter statements for fiscal 2023, 2024 and 2025 (plus the fiscal 2026 first-quarter statements, unused). Fiscal 2021 and 2022 come from the filings listed on Apple's investor relations page, which are not in that folder.
2. **Put every assumption on one sheet.** The Assumptions sheet holds the forecast drivers (segment growth, margins, working-capital days, capital returns, the cost-of-capital inputs). Inputs are blue, calculations black. One cell, `B62`, switches the whole model between the three cases.
3. **Forecast fiscal 2026 to 2029.** Revenue grows by product line and Services, margins follow the trends in the filings, and cash comes out of the cash flow statement. There is no balancing plug: the balance sheet balances only because the three statements agree with each other.
4. **Value the forecast with a DCF.** A **discounted cash flow (DCF)** adds up future cash, each year shrunk by a discount rate because cash later is worth less than cash now. The cash used is **unlevered free cash flow**, which is cash generated by the business before paying lenders. The discount rate is the **WACC** (weighted average cost of capital), the blended return that shareholders and lenders require: 9.34% here, from a 10.0% cost of equity, a 3.4% after-tax cost of debt and 90/10 weights. After the last forecast year, a **terminal value** assumes cash flow grows 2.5% a year forever. Cash is discounted from the 28 Sep 2026 valuation date. These are on the DCF sheet.
5. **Show the range.** The DCF sheet also has two sensitivity grids (value per share as the discount rate and growth change) and a football field, a table that sets the DCF range beside multiples-based values, the 52-week price range and analyst targets.
6. **Solve the reverse DCF.** `validate_model.py` finds the discount rate at which the same cash flows give $338.40. That is the 5.30% above.
7. **Write the validator.** `validate_model.py` reads the workbook's saved values and recomputes outside Excel. It does four things. It re-adds every **accounting identity**, a rule that must always hold (for example assets equal liabilities plus equity, or gross profit equals revenue minus cost of sales). It checks that each line on the Validation tab matches the statement cell it was copied from. It rebuilds the valuation. It rebuilds the ratios from the traced line items.
8. **Test the validator by breaking the model.** `tests/test_validate_model.py` holds 22 tests. 15 of them are **fault-injection tests**: each copies the workbook, damages one thing (a total that no longer adds up, a terminal value discounted one year too many, a cash flow reading the wrong year's balance sheet, a ratio on the wrong denominator and so on) and asserts that the validator fails (one of the 15 deletes the Validation tab). A checker that has only ever seen a correct file proves little, so this shows it can catch errors. The other 7 check the clean run, a rounding difference that must still pass, a missing file, and that `--json` leaves the printed report unchanged.
9. **Test this page against the validator.** `tests/test_readme_numbers.py` (6 tests) runs the validator with `--json`, formats each figure at the precision this page and `Apple/README.md` print it, and fails if either page shows anything else. It also checks that `outputs/valuation.json` matches a fresh run and that the test count stated here is the real one.

![DCF sheet showing the free cash flow build, discounting and valuation summary](../images/apple_dcf.png)

*The DCF sheet. FY2026 ended on 26 Sep 2026, before the valuation date, so its cash is counted in net cash instead of being discounted.*

![Validation tab with each income-statement line for FY21 to FY25 ticked against the 10-K page it came from](../images/apple_validation.png)

*The Validation tab: each historical line is tied to the filing page it came from.*

## Problems I hit

- **The first validator passed a model whose statements were all 1s.** It added up the Validation tab's own copy of the numbers, which proved that copy was consistent and proved nothing about the real statements. The code records that with every numeric cell on the income statement and balance sheet replaced by the number 1, it still printed "19 of 19 matched". The fix was the transcription check: it reads the statement cells directly and compares them with the Validation tab, row by row and year by year.
- **An independent review found four errors the workbook and the validator had both missed.** The cash flow statement read each forecast year's working-capital and debt movements from the year before. "Net cash" used the wrong year. Nine fiscal 2025 balance-sheet lines did not match the 10-K even though their totals did. A balance-sheet line was acting as a plug, so the balance check could not fail. The validator had reused some of the workbook's own cell references, which is why it agreed with the errors. All four are fixed, the validator now rebuilds these figures from the balance sheet itself, and the value per share moved from $135.98 to $139.50 (`docs/METHODOLOGY.md`, Review history).
- **An older workbook discounted the terminal value one year too many.** That understated the value of the business. The DCF now discounts the terminal value from the end of fiscal 2029, and one fault-injection test (`test_a_terminal_value_discounted_one_period_too_many_is_caught`) puts the over-discounted figure back and checks the validator fails.
- **The test helper could not save the workbook with openpyxl.** Saving with openpyxl discards every saved formula result, so tests that damaged one cell failed for the wrong reason. `tests/xlsx_surgery.py` instead edits a single cached value inside the .xlsx file and leaves everything else alone.

## Data

| Source | Terms | Coverage | Date |
|---|---|---|---|
| [Apple SEC filings](https://investor.apple.com/sec-filings/default.aspx) (10-K), also on SEC EDGAR (CIK 0000320193) | public filings | income statement, balance sheet, cash flow statement | fiscal 2021 to 2025 |
| Apple investor relations press releases, same site | public | sales and gross margin for Products and Services | fiscal 2021 to 2025 |
| Share price | Excel STOCKHISTORY | close of $338.40; 52-week range $245.27 to $341.07 | 28 Sep 2026 |
| Analyst targets, [stockanalysis.com AAPL forecast](https://stockanalysis.com/stocks/aapl/forecast/) | public page | 44 analysts, low $215, median $340, high $405 | 29 Sep 2026 |

## Limits

- **One company, one set of assumptions.** The forecast drivers (growth, margins, tax rate, beta, terminal growth) are my judgement from the filings. The Validation tab also flags forecasts that leave a plausibility range (revenue growth between -5% and +15%, operating margin between 25% and 40%, tax rate between 10% and 25%, and similar). The ranges are wide, so passing them is a weak test, and the validator does not re-run them.
- **Bear and Bull values are recorded, not re-derived.** They were saved with each scenario active. Switching `B62` recalculates them, but the validator prints them as recorded. It also does not cover the Dashboard or Pivots tabs. The tornado chart and the growth-by-margin grid on the DCF sheet are not checked either, and both use a simpler one-stage build, so their centres differ from $139.50 (the grid's middle cell is $126.20).
- **One flagged difference remains.** For fiscal 2021 to 2023, ending cash on the cash flow statement differs from balance-sheet cash by 989, 1,331 and 772 million dollars, because Apple's cash flow statement then included restricted cash. The validator reports it as advisory, not as an error.
- **Not tested in LibreOffice.** The workbook has not been opened or tested in LibreOffice, so I make no claim that it works there. The validator reads the values saved in the file.
- **Fiscal 2026 first-quarter statements** are in `Source_filings/` but not used.

## How to run

Needs Python 3 with `openpyxl` (and `pytest` for the tests), as listed in `requirements.txt`. To explore the model, open `Apple/Apple_Financial_Model.xlsx` in Excel and change the scenario in cell `B62` of the Assumptions sheet.

```bash
pip install -r requirements.txt
python validate_model.py         # rebuilds the checks and prints the results above
python validate_model.py --json  # the same, and writes outputs/valuation.json
python -m pytest                 # 28 tests; takes a few minutes
```

## Project structure

```
Apple/Apple_Financial_Model.xlsx   the model: assumptions, statements, ratios, DCF, validation tab
Apple/Source_filings/              the 10-K and quarterly statement PDFs behind the historicals
Apple/README.md                    tabs and key assumptions of the model
validate_model.py                  the independent validator
outputs/valuation.json             every figure the validator reports, unrounded (written by --json)
tests/                             fault-injection tests, the README-figure test and the xlsx editing helper
images/                            screenshots of the model
docs/METHODOLOGY.md                full method and review history
```

## License

MIT. See [`LICENSE`](../LICENSE). Sources: SEC EDGAR filings (CIK 0000320193), Apple investor relations, and stockanalysis.com for the analyst range.

Alven Yuka · [LinkedIn](https://www.linkedin.com/in/alven-yuka-610b78174/) · [Email](mailto:alvenyuka2@gmail.com)
