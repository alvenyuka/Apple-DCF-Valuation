# Is Apple Worth Its Share Price?

One Apple share cost $338.40 on 28 September 2026. I built an Excel model from Apple's annual reports to see what the business behind it might be worth.

[![models validated](https://github.com/alvenyuka/Apple-DCF-Valuation/actions/workflows/ci.yml/badge.svg)](https://github.com/alvenyuka/Apple-DCF-Valuation/actions/workflows/ci.yml)

![Bar chart of my value per share, as built and after two fixes, scaled by Apple's 2026 cash or profit. Cautious case: $75.86, $71.28, $86.42. Main case: $139.50, $146.47, $182.23. Hopeful case: $265.54, $291.34, $362.11. The market price is $338.40.](images/value_vs_price.png)

**My main estimate is $139.50.** After fixing two weaknesses I found in it, that becomes $146.47 to $182.23, still about half the market price. Only my hopeful case gets past $338.40, and only after the fixes and on the kinder of two ways to apply them.

The model is in [Excel](Apple/Apple_Financial_Model.xlsx), and the [notebook](https://nbviewer.org/github/alvenyuka/Apple-DCF-Valuation/blob/main/notebooks/01_Guided_Model_Walkthrough.ipynb) rebuilds and tests it in Python.

## What a buyer has to believe

A share is worth the cash the company will earn for its owners, counted for less the longer they wait. That is a discounted cash flow, or DCF. Working backwards from $338.40, and keeping the rest of my main case fixed, it takes one of these, or a bit of both:

- **Buyers accept a low return.** On my cash forecast they would earn 5.30% a year, or 5.52% to 6.25% after my fixes. I ask for 9.34%, because shares are riskier than government bonds, which I put at 4.5%.
- **Or cash grows very fast.** It would need to rise 14% to 17% a year for ten years after 2029, before slowing to 2.5%. Apple's operating profit grew 5.1% a year from 2021 to 2025, then 18.8% in 2026.

I would not call the price wrong. Buyers may see Apple as safe enough to accept less.

## From the statements to $139.50

1. **Copied five years of statements** from Apple's reports, 2021 to 2025. How I checked them is below.
2. **Looked for what drives profit.** Product sales barely moved. Services, such as the App Store and iCloud, grew from 18.7% of sales to 26.2%. In 2025 they kept 75.4% of each dollar after direct costs, against 36.8% for products.
3. **Forecast 2026 to 2029.** Services grow 10.5% a year and products about 3%, so most of the extra profit comes from Services.
4. **Turned profit into cash.** I took off tax, added back depreciation (a cost that uses no cash), subtracted new equipment, and added cash released by day-to-day operations. That gives $131bn in 2027, rising to $149bn in 2029.
5. **Counted later cash for less,** at 9.34% a year. After 2029 I assume it grows 2.5% a year forever.
6. **Added it up.** Fiscal 2026 had just ended when I set the value, so its cash is counted with the money Apple already holds:

| Piece | Value today |
|---|---:|
| Cash from 2027 to 2029 | $349bn |
| All cash after 2029 | $1,702bn |
| Cash and investments, less debt (my forecast for the end of fiscal 2026) | $41.4bn |
| **Shared between 15,005 million shares** | **$139.50 each** |

## I marked my own forecast

Apple reported its 2026 results five weeks after my valuation date, so I compared them with what I had predicted.

![Bar chart of fiscal 2026 in $ billions, my forecast then Apple's reported figure: sales 437 and 479, operating profit 143 and 158, net profit 121 and 132, cash after equipment 154 and 136](images/forecast_vs_reported.png)

I expected sales to grow 5.0%. They grew 15.1%. Profit beat my forecast too, though cash came in 11% lower. Nine months of that year were already public when I set the price, and I had not used them. That is the first weakness. The second is that my forecast stopped in 2029 and dropped straight to 2.5% growth, when a company would slow down gradually.

To fix them, I restart from the reported results and let growth fade over ten more years. Restarting from Apple's profit gives $182.23, and from its cash $146.47. I lean towards profit, because my 2026 cash forecast included a one-off boost, but that assumes cash catches up.

## Checking the spreadsheet

One wrong cell in a model like this can change the answer without anyone noticing. So I check it twice, outside Excel:

| Check | Result |
|---|---|
| Do my figures match the PDFs Apple published? | 255 of 255 |
| Do the totals, ratios and valuation come out the same in Python? | all of them |

The first check is new, and it found six figures I had copied wrongly, such as a 2025 dividend of $1.06 that should be $1.02. A seventh, the 2022 dividend, is not in those PDFs. None of them affects the values above, and all are fixed.

## Choices I made

- **I left the $139.50 in place rather than quietly replacing it.** It is what I estimated for that day. The fixes use results that came out later, so I show both.
- **I check against Apple's PDFs, not only against the workbook.** My first checker compared the workbook with itself. It once passed a copy where I had replaced the statements with 1s.
- **I show three cases instead of one answer.** Small changes in growth and risk move the value a lot.

## Limits

- The growth, profit margin and risk figures are my judgement. The hopeful value is more than three times the cautious one.
- 83% of the value of the business, before adding its net cash, comes from the years after 2029. Those are the hardest to predict.
- The two fixed figures scale my old forecast. They are not a full rebuild on the 2026 statements, which is what I would do next.
- The PDFs cover 2022 to 2025, with dividends from 2023. For 2021, only the main lines were compared with the SEC's data, and only once.

## How to run it

Open the workbook in Excel. Cell `B62` on the Assumptions sheet switches between the three cases (Bear, Base and Bull).

```bash
pip install -r requirements.txt
python check_filings.py    # compares the workbook with Apple's PDFs
python validate_model.py   # rebuilds the totals and the valuation
python -m pytest           # runs the tests
```

The inputs, sources and mistakes I fixed are in the [technical notes](docs/TECHNICAL_NOTES.md).

## License

MIT, see [LICENSE](LICENSE). Source: Apple's filings with the US Securities and Exchange Commission. This is a practice project, not investment advice.

Alven Yuka · [LinkedIn](https://www.linkedin.com/in/alven-yuka-610b78174/) · [Email](mailto:alvenyuka2@gmail.com)
