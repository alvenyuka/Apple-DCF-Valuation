"""Compare the workbook with the statements Apple published.

validate_model.py shows that the workbook agrees with itself. This script opens
the PDFs in Apple/Source_filings/ and checks that the figures were copied
correctly in the first place.

    python check_filings.py

Fiscal 2022 to 2025 are covered, except dividends per share, which start in
2023. The folder has no filing with fiscal 2021 in it.
"""
import logging
import re
import sys
from pathlib import Path

import openpyxl
import pypdf

REPO = Path(__file__).resolve().parent
WORKBOOK = REPO / "Apple" / "Apple_Financial_Model.xlsx"
FILINGS = REPO / "Apple" / "Source_filings"

# Each PDF shows its own year first and the year before second.
# Year: (PDF, position of that year)
YEARS = {
    "FY22": ("FY23_Q4_Consolidated_Financial_Statements.pdf", 1),
    "FY23": ("FY23_Q4_Consolidated_Financial_Statements.pdf", 0),
    "FY24": ("FY24_Q4_Consolidated_Financial_Statements.pdf", 0),
    "FY25": ("FY25_Q4_Consolidated_Financial_Statements.pdf", 0),
}

# Page number in the PDF, and the columns the four years sit in on each sheet
SHEETS = {
    "IS": {"page": 0, "columns": {"FY22": "C", "FY23": "D", "FY24": "E", "FY25": "F"}},
    "BS": {"page": 1, "columns": {"FY22": "D", "FY23": "E", "FY24": "F", "FY25": "G"}},
    "CFS": {"page": 2, "columns": {"FY22": "C", "FY23": "D", "FY24": "E", "FY25": "F"}},
}

# Sheet, row, the words Apple uses, and which time those words appear on the page
LINES = [
    ("IS", 8, "Products", 1),
    ("IS", 13, "Services", 1),
    ("IS", 14, "Total net sales", 1),
    ("IS", 18, "Products", 2),
    ("IS", 19, "Services", 2),
    ("IS", 20, "Total cost of sales", 1),
    ("IS", 21, "Gross margin", 1),
    ("IS", 25, "Research and development", 1),
    ("IS", 26, "Selling, general and administrative", 1),
    ("IS", 27, "Total operating expenses", 1),
    ("IS", 28, "Operating income", 1),
    ("IS", 34, "Other income/(expense), net", 1),
    ("IS", 35, "Income before provision for income taxes", 1),
    # The line above also ends with these words
    ("IS", 36, "Provision for income taxes", 2),
    ("IS", 38, "Net income", 1),
    ("IS", 42, "Basic", 1),
    ("IS", 43, "Diluted", 1),
    ("IS", 44, "Diluted", 2),
    ("IS", 52, "Americas", 1),
    ("IS", 53, "Europe", 1),
    ("IS", 54, "Greater China", 1),
    ("IS", 55, "Japan", 1),
    ("IS", 56, "Rest of Asia Pacific", 1),
    ("IS", 9, "iPhone", 1),
    ("IS", 10, "Mac", 1),
    ("IS", 11, "iPad", 1),
    ("IS", 12, "Wearables, Home and Accessories", 1),
    ("BS", 5, "Cash and cash equivalents", 1),
    ("BS", 6, "Marketable securities", 1),
    ("BS", 7, "Accounts receivable, net", 1),
    ("BS", 9, "Vendor non-trade receivables", 1),
    ("BS", 8, "Inventories", 1),
    ("BS", 10, "Other current assets", 1),
    ("BS", 11, "Total current assets", 1),
    ("BS", 15, "Marketable securities", 2),
    ("BS", 14, "Property, plant and equipment, net", 1),
    ("BS", 16, "Other non-current assets", 1),
    ("BS", 17, "Total non-current assets", 1),
    ("BS", 18, "Total assets", 1),
    ("BS", 21, "Accounts payable", 1),
    ("BS", 22, "Other current liabilities", 1),
    ("BS", 23, "Deferred revenue", 1),
    ("BS", 24, "Commercial paper", 1),
    ("BS", 25, "Term debt", 1),
    ("BS", 26, "Total current liabilities", 1),
    ("BS", 29, "Term debt", 2),
    ("BS", 30, "Other non-current liabilities", 1),
    ("BS", 31, "Total non-current liabilities", 1),
    ("BS", 32, "Total liabilities", 1),
    # The share capital line ends "... shares issued and outstanding, respectively"
    ("BS", 35, "outstanding, respectively", 1),
    ("BS", 36, "Accumulated deficit", 1),
    ("BS", 37, "Accumulated other comprehensive loss", 1),
    ("CFS", 7, "beginning balances", 1),
    ("CFS", 11, "Net income", 1),
    ("CFS", 10, "Depreciation and amortization", 1),
    ("CFS", 12, "Share-based compensation expense", 1),
    ("CFS", 14, "operating activities", 3),
    ("CFS", 19, "Payments for acquisition of property, plant and equipment", 1),
    ("CFS", 17, "investing activities", 2),
    ("CFS", 24, "Payments for dividends and dividend equivalents", 1),
    ("CFS", 25, "Repurchases of common stock", 1),
    ("CFS", 27, "Cash used in financing activities", 1),
    ("CFS", 30, "ending balances", 1),
]

# Dividends per share are only in the full annual report, newest year first
ANNUAL_REPORT = "_10-K-2025-As-Filed.pdf"
DIVIDENDS_PAGE = 34
DIVIDEND_YEARS = ["FY25", "FY24", "FY23"]

NUMBER = re.compile(r"\(?\d[\d,]*(?:\.\d+)?\)?")


def read_page(pdf_name, page):
    """The text of one PDF page, without dollar signs and footnote marks."""
    logging.getLogger("pypdf").setLevel(logging.ERROR)
    text = pypdf.PdfReader(FILINGS / pdf_name).pages[page].extract_text()
    for mark in ("/dollarsign", "$", "(1)"):
        text = text.replace(mark, " ")
    return text


def find_label(text, label, occurrence):
    """Where the label ends. The PDFs put stray spaces inside words ("Ter m debt")."""
    letters = [re.escape(letter) for letter in label if letter != " "]
    matches = list(re.finditer(r"\s*".join(letters), text, flags=re.IGNORECASE))
    if len(matches) < occurrence:
        raise ValueError(f"{label!r} appears {len(matches)} times, expected {occurrence}")
    return matches[occurrence - 1].end()


def to_number(text):
    """'(3,068)' is Apple's way of writing -3068."""
    value = float(text.strip("()").replace(",", ""))
    if text.startswith("("):
        return -value
    return value


def filed_value(text, label, occurrence, sheet, position):
    """The figure Apple printed beside a label, for the year at this position."""
    start = find_label(text, label, occurrence)
    numbers = NUMBER.findall(text[start:start + 120])
    if sheet == "IS":
        # Two quarterly figures come before the two yearly ones
        position = position + 2
    return to_number(numbers[position])


def compare():
    """One row per figure: sheet, line, year, workbook value, filed value."""
    book = openpyxl.load_workbook(WORKBOOK, data_only=True)
    rows = []
    for year, (pdf_name, position) in YEARS.items():
        pages = {}
        for sheet in SHEETS:
            pages[sheet] = read_page(pdf_name, SHEETS[sheet]["page"])
        for sheet, row, label, occurrence in LINES:
            filed = filed_value(pages[sheet], label, occurrence, sheet, position)
            if (sheet, row) == ("IS", 44):
                # Apple reports shares in thousands, the workbook in millions
                filed = round(filed / 1000)
            cell = SHEETS[sheet]["columns"][year] + str(row)
            rows.append({"sheet": sheet, "cell": cell, "line": label, "year": year,
                         "workbook": book[sheet][cell].value, "filed": filed})

    text = read_page(ANNUAL_REPORT, DIVIDENDS_PAGE)
    start = find_label(text, "declared per share or RSU", 1)
    dividends = NUMBER.findall(text[start:start + 60])
    for i, year in enumerate(DIVIDEND_YEARS):
        cell = SHEETS["IS"]["columns"][year] + "45"
        rows.append({"sheet": "IS", "cell": cell, "line": "Dividends declared per share", "year": year,
                     "workbook": book["IS"][cell].value, "filed": to_number(dividends[i])})
    return rows


def main():
    rows = compare()
    different = []
    for row in rows:
        if abs(row["workbook"] - row["filed"]) > 0.001:
            different.append(row)
            print(f"DIFFERENT  {row['sheet']}!{row['cell']}  {row['line']}, {row['year']}: "
                  f"workbook {row['workbook']:,}, Apple {row['filed']:,}")
    print(f"{len(rows) - len(different)} of {len(rows)} figures match Apple's published statements")
    return 1 if different else 0


if __name__ == "__main__":
    sys.exit(main())
