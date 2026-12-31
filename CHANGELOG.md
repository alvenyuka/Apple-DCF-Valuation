# Changelog

What changed in each version.

## [Unreleased]

### Fixed

- Seven per-share figures copied wrongly from the filings: 2025 basic earnings per share, diluted shares for
  2024 and 2025, and dividends for 2022 to 2025. The $139.50 does not change.
- Cell notes in the workbook that described an older version of the model.
- The 2029 column was dated 30 September. The year ends on 29 September.

### Added

- `check_filings.py` compares 255 figures with the PDFs Apple published.
- My 2026 forecast against the results Apple reported, and two tests of how much my assumptions hold the value down.
- `outputs/scenario_cash.csv`, so the Bear and Bull values can be rebuilt in Python.

### Changed

- The notebook has 38 cells instead of 207 and starts by checking the copied figures.
- The README is rewritten, and `docs/METHODOLOGY.md` is merged into `docs/TECHNICAL_NOTES.md`.

## [1.0.0] - 2026-10-22

The first release. It records the Apple model and its validator as published, and adds a
test that ties the README figures to the validator.

### Added

- `python validate_model.py --json` writes every figure the report prints, unrounded, to
  `outputs/valuation.json`, together with the workbook's SHA-256. The printed report is unchanged.
- `tests/test_readme_numbers.py`: each figure in `README.md` and `Apple/README.md` is checked against
  a fresh validator run at the precision the page prints it, as are the committed JSON file and the
  stated test count.
- This changelog and a pull request template.

### Changed

- README: links the sources, defines the Bear, Base and Bull cases, WACC and net cash, and states
  that the tornado chart and the growth-by-margin grid are not checked by the validator.

### State of the model at this release

- Base-case DCF value of $139.50 a share against a $338.40 close on 28 Sep 2026. The price implies
  a 5.30% discount rate on the same cash flows, and the terminal value is 83% of enterprise value.
- Validator: 20 of 20 accounting identities, 56 of 56 line items, 23 of 23 valuation figures and
  19 of 19 ratios, with one advisory note (restricted cash in FY2021 to FY2023). 27 tests.
