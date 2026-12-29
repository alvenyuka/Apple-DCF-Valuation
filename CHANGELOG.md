# Changelog

All notable changes to this project are recorded here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and versions follow
[Semantic Versioning](https://semver.org/spec/v2.0.0.html): a new check or document is a minor
version, a change to a published figure or to how a figure is calculated is a major one.

## [Unreleased]

### Changed

- `README.md` is a short plain-English front page. The previous README is now `docs/TECHNICAL_NOTES.md`.
- The guided notebook is shorter: 150 cells instead of 207. No figure changes.

### Fixed

- The notebook had last been run before the workbook was updated. It is re-run on the current workbook, and
  `outputs/notebook_results.json` now carries that workbook's fingerprint.

## [1.0.0] - 2026-10-22

The first tagged release. It records the Apple model and its validator as published, and adds a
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

[1.0.0]: https://github.com/alvenyuka/Financial-Analyst/releases/tag/v1.0.0
