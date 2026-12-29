# Apple Valuation Model

This is an Excel model that estimates what one Apple share is worth, built from the company's annual reports. A separate Python program checks my arithmetic.

[![models validated](https://github.com/alvenyuka/Apple-DCF-Valuation/actions/workflows/ci.yml/badge.svg)](https://github.com/alvenyuka/Apple-DCF-Valuation/actions/workflows/ci.yml)

![Table of Apple share values by method: my main estimate is $139.50, against a market price of $338.40](images/apple_football_field.png)

## The problem

A share price tells you what people are paying today. It does not tell you whether that is a fair price. One way to judge is to estimate the cash a company will earn in future and ask what that cash is worth now. This is called a discounted cash flow, or DCF.

A valuation spreadsheet also has many linked formulas, and one wrong cell can change the answer without anyone noticing. So I wanted an independent check on my own work.

## What I found

**1. What is a share worth?** **$139.50** with my main assumptions. On 28 Sep 2026 the market price was $338.40. The table above also shows quicker methods that compare the price with Apple's profits. They land closer to the market, but partly because they use the prices investors already paid for Apple's profits in the past. So they are not independent proof that the market is right.

**2. What if I am too careful, or too hopeful?** My cautious case gives $75.86 and my optimistic case gives $265.54. Even the optimistic one is below the market price.

**3. So what are buyers expecting?** At $338.40, a buyer would earn about 5.30% a year if my cash forecast came true. My model asks for 9.34%. Either buyers accept a lower return, or they expect Apple to earn more than I do.

**4. Is the arithmetic right?** For the main case, yes. The Python program rebuilt 23 valuation figures and all of them matched the workbook. It checks the maths, not my opinion about the future.

## How I built it

1. I copied five years of figures from Apple's annual reports, noting the page each number came from.
2. I checked the copied figures: every subtotal is added up again, and what Apple owns must equal what it owes plus what its owners hold.
3. I put my assumptions on one sheet, so anyone can change them and see what happens.
4. I forecast sales, profit and cash for fiscal 2026 to 2029, then converted the cash into today's value.
5. I wrote the Python checker, which redoes the maths outside Excel.

The [notebook](https://nbviewer.org/github/alvenyuka/Apple-DCF-Valuation/blob/main/notebooks/01_Guided_Model_Walkthrough.ipynb) explains the model one small step at a time.

![The valuation sheet in Excel, from yearly cash flow to value per share](images/apple_dcf.png)

## Choices I made

- **I check the workbook with a separate Python program instead of Excel's own tick marks.** Excel can mark a wrong formula as correct, because it uses the same formulas to check itself.
- **I show three cases rather than one answer.** Nobody knows the future, so a range is more useful.
- **I do not trust a clean pass until I have broken the model on purpose.** My first checker passed a workbook where I had replaced the statement figures with 1s.

## Limits

- The forecast is my own judgement. Different growth or return assumptions give a different value.
- 83% of the value comes from the years after the forecast ends, which are the hardest to predict.
- The Python program does not recalculate the cautious and optimistic cases.

## How to run it

Open `Apple/Apple_Financial_Model.xlsx` in Excel. To switch between the three cases, change cell `B62` on the Assumptions sheet.

To run the checker:

```bash
pip install -r requirements.txt
python validate_model.py    # recalculates and compares
python -m pytest            # runs the tests, takes a few minutes
```

## Where things are

Start with `Apple/Apple_Financial_Model.xlsx`. The checker is `validate_model.py`. For the discount rate, sources and errors I fixed, see the [technical notes](docs/TECHNICAL_NOTES.md).

## License

MIT, see [LICENSE](LICENSE). Source: Apple's filings with the US Securities and Exchange Commission.

Alven Yuka · [LinkedIn](https://www.linkedin.com/in/alven-yuka-610b78174/) · [Email](mailto:alvenyuka2@gmail.com)
