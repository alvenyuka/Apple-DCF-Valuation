# Technical notes

The method, inputs and mistakes behind the [README](../README.md). Current figures come from `outputs/valuation.json`, `outputs/notebook_results.json` or the workbook. Money is in US dollars, and fiscal years end in late September.

## Data

| Source | Used for |
|---|---|
| Apple's 10-K filings for fiscal 2022, 2023 and 2025 | Statements for 2021 to 2025, with a page number beside each line on the Validation sheet |
| Fourth-quarter statements for 2023, 2024 and 2025, and the 2025 10-K (in `Apple/Source_filings/`) | Read by `check_filings.py` |
| [SEC company data](https://data.sec.gov/api/xbrl/companyfacts/CIK0000320193.json), 10-K filed 3 November 2026 | Reported 2026 results, in `Apple/Source_filings/fy2026_reported.csv` |
| Excel's STOCKHISTORY | $338.40 close on 28 September 2026 |

`Source_filings/` also has the first-quarter 2026 statements, which nothing uses.

## The forecast

Every input is on the Assumptions sheet. The main ones for 2026 to 2029:

| Input | Cautious (Bear) | Main (Base) | Hopeful (Bull) | Main case is based on |
|---|---:|---:|---:|---|
| iPhone sales growth | 0% | 3% | 6% | judgement |
| Services sales growth | 6% | 10.5% | 14% | below the 13.5% of 2025 |
| Products gross margin | 36% | 37% | 40.5% | 2024 and 2025 average |
| Services gross margin | 74% | 76% | 78% | 75.4% in 2025, and rising |
| Tax rate | 18% | 15% | 13% | 2021 to 2025 average, without the one-off EU charge in 2024 |
| Beta | 1.25 | 1.1 | 0.95 | judgement |
| Safe rate | 5% | 4.5% | 4% | judgement |
| Growth after the forecast | 2% | 2.5% | 3% | judgement |

Nothing forces the balance sheet to balance. It balances because the cash flow statement is complete. Long-term securities are sold when cash would fall below $23.6bn, the lowest year-end balance from 2021 to 2025.

## The valuation

- **Required return (WACC): 9.34%.** Shareholders 10.0% (4.5% + 1.1 × 5.0%), lenders 3.4% after tax, weighted 90/10.
- **Free cash flow:** operating profit after tax, plus depreciation, less equipment, plus cash released by working capital. Share-based pay is left in as a cost, so the 2026 figure is $140.1bn. The README's comparison with Apple uses cash from operations less equipment, $153.6bn, because that is what Apple's statements show.
- **Timing:** fiscal 2026 ended two days before the valuation date, so its cash is in net cash. The next three years are discounted by 0.99, 2.01 and 3.00 years.
- **Share count:** the 2025 average, while net cash is after the buybacks I forecast for 2026. Using my forecast 2026 count (14,638 million) for both gives $142.99.
- **After 2029:** cash grows 2.5% a year forever (Gordon growth). This is 83% of the business value.

| Main case | |
|---|---:|
| Value of the business | $2.05tn |
| Net cash, fiscal 2026 forecast | $41.4bn |
| Value of the shares | $2.09tn |
| Diluted shares | 15,004.7 million |
| **Value per share** | **$139.50** |
| Market value at $338.40 | $5.08tn |

## Testing the result

Each row changes one thing about the main case, unless it says otherwise.

| Change | Value per share |
|---|---:|
| No growth at all from 2027 | $95.94 |
| Debt at its actual 1.5% of the total, not 10% (return 9.90%) | $129.01 |
| Beta of 1.3 | $123.49 |
| Beta of 0.8 | $173.35 |
| Return up half a point, long-run growth down half a point | $123.00 |
| Return down half a point, long-run growth up half a point | $161.64 |
| Restart from the reported 2026 profit | $158.25 |
| Restart from the reported 2026 cash | $127.29 |
| Ten more years, growth fading from 6.7% to 2.5% | $160.74 |

Restarting and the ten more years together, for all three cases:

| Case | Required return | As built | Restarted from cash | Restarted from profit |
|---|---:|---:|---:|---:|
| Cautious | 11.0% | $75.86 | $71.28 | $86.42 |
| Main | 9.3% | $139.50 | $146.47 | $182.23 |
| Hopeful | 7.8% | $265.54 | $291.34 | $362.11 |

Restarting multiplies a case's cash forecast by what Apple reported for 2026 over what that case expected: $158,063m of operating profit against $142,699m in the main case, or $136,056m of cash after equipment against $153,636m. It also uses the reported net cash ($56.8bn) and diluted shares (14,720 million). Those results came out after the valuation date, so this checks the model. It is not an estimate anyone could have made that day.

Profit beat the main case by 10.8% and cash missed by 11.4%, so the choice matters. The main case counted on $18.8bn from working capital in 2026, against less than $2bn in each later year. That makes the cash comparison look worse than the underlying business, which is why I lean towards profit. The hopeful case passes the market price only on that version. It had expected more profit than Apple reported ($164,313m), so its gain comes from the ten more years.

Working backwards from $338.40 in the main case: a return of 5.30%, or cash growth after 2029 of 16.0% a year for ten years. Restarted from profit, the return is 6.25% with the ten more years, or the growth needed is 14.2%. Restarted from cash, they are 5.52% and 17.5%.

The workbook's DCF sheet also compares the result with price-to-earnings and EV/EBITDA multiples. Those give $241 to $315 a share, but they apply Apple's own past multiples (34 to 38 times earnings, 25 to 29 times EBITDA), so they assume the market has been right.

## Checking the workbook

**`check_filings.py`** reads the PDFs and compares 255 figures, line by line, for 2022 to 2025. Dividends per share come from the 2025 10-K, which starts at 2023. No filing in the folder covers 2021. I compared that year's main lines once with the SEC's data and they matched, but its product and region splits were not in that download.

**`validate_model.py`** redoes the arithmetic from the saved cell values:

| Check | Result |
|---|---:|
| Accounting rules, such as assets = liabilities + equity | 20 of 20 |
| Validation sheet lines matching the statement sheets | 56 of 56 |
| Valuation figures | 23 of 23 |
| Ratios | 19 of 19 |

It also prints one note. For 2021 to 2023, cash on the cash flow statement is higher than on the balance sheet by 989, 1,331 and 772 million dollars, because it then included restricted cash. Both are as Apple filed them.

The tests break a copy of the workbook in different ways and check that each fault is caught. They change saved values inside the file directly (`tests/xlsx_surgery.py`), because saving with openpyxl wipes every formula result.

**Not checked:** the Dashboard and Pivots sheets, and two side tools on the DCF sheet (the tornado chart and the growth-by-margin grid). Those two use a simpler method, so their centre is not $139.50. `outputs/scenario_cash.csv` was saved from Excel by switching `B62`, and the notebook rebuilds all three values from it.

## Mistakes I fixed

- **Seven per-share figures were copied wrongly** (December 2026): 2025 basic earnings per share, diluted shares for 2024 and 2025, and dividends for 2022 to 2025. The fix also moves forecast earnings per share by less than a tenth of a cent, and the price-to-earnings values by about two cents. Several cell notes in the workbook were out of date and are corrected too. The 2029 column was dated 30 September instead of 29 September.
- **My checker could not see copying errors.** It compared the Validation sheet with the statement sheets, both typed by me. An early version even passed a workbook whose income statement and balance sheet were all 1s.
- **The forecast ignored nine months of published results.** Apple had already sold $364.4bn in fiscal 2026, against my full-year forecast of $436.9bn.
- **The cash flow statement read the wrong year** (October 2026). Working capital and debt movements came from the year before, net cash was a year old, nine 2025 balance sheet lines were wrong, and one line was forcing the balance sheet to balance. Fixing these moved the value from $135.98 to $139.50.
- **The value after 2029 was discounted one year too many** in the first version.
