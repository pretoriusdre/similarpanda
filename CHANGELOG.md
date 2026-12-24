# Changelog

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project uses [Semantic Versioning](https://semver.org/).

## [0.3.0] - 2026-12-25

### Added

- `open_file` helper, which opens the report on Windows and prints its location on other systems.
- Automated tests.
- This changelog.

### Changed

- Repeated values in the key column, including more than one blank, now raise a `ValueError`. Previously they gave false results.
- Input columns named `Row status` or `Value changes` now raise a `ValueError`, as the report adds columns with these names.
- Whole numbers are no longer shown as decimals in the `Value changes` column, for example `114` instead of `114.0`. `get_all_tables_in_excel` also keeps them whole when a column has blank cells.
- All columns in `df_changes` now have the `object` type, and missing values are `None`.
- Packaging moved from Poetry to uv, with a `uv.lock` file.
- pandas 3 is now supported.
- `ipykernel` is now a development dependency, so it is no longer installed with the module.

### Removed

- `requirements.txt`. Use `uv sync` or `pip install .` instead.

### Fixed

- Report rows follow the order of the new data again, followed by deleted rows. They were sorted by key with pandas 2.2 and later.
- Changes to very large integers are no longer missed.
- Columns named `row_id`, or a column `X` alongside `X_old`, no longer cause wrong results or errors.
- Empty tables, `pd.NA` values and column names that aren't text no longer cause errors.
- Text starting with `=` is written to the report as text, not as a formula.
- The notebook reads data copied from Excel correctly.

## [0.2.0] - 2025-02-14

### Added

- `pyproject.toml` and the MIT license.

### Changed

- Updated dependencies.
