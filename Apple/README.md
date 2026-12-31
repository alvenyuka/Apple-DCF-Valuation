# The workbook

`Apple_Financial_Model.xlsx` has Apple's three financial statements for fiscal 2021 to 2025, my forecast to 2029, and the valuation. There are no macros or links to other files.

| Sheet | What is on it |
|---|---|
| Cover | Sources and colour code: blue for inputs, black for formulas, green for links between sheets |
| Dashboard | Charts and headline figures |
| Assumptions | Every input. `B62` switches between the Bear, Base and Bull cases |
| IS, BS, CFS | Income statement, balance sheet and cash flow statement |
| Ratios | Margins, returns and debt ratios |
| DCF | The valuation, from cash flow to value per share |
| Validation | Each reported line with the filing page it came from |
| Pivots | Summary tables |

![The DCF sheet, from yearly cash flow to $139.50 per share](../images/apple_dcf.png)

The filings I used are in [`Source_filings/`](Source_filings/). The inputs and their reasons are in the [technical notes](../docs/TECHNICAL_NOTES.md).
