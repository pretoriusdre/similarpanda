# similarpanda

A module to check for differences between pandas DataFrames and generate a report in Excel format.

This is helpful in a workplace setting where you might need to compare different versions of an Excel file.

## Features

- Compares two pandas DataFrames to detect changes.
- Generates an Excel report highlighting added, removed, and modified data.
- Supports key-based comparison or row-position matching.
- Uses built-in Excel styles to visually distinguish changes.
- Ignores formulas and formatting, focusing on cell values.

## Installation

Requires Python 3.12 or later. This project uses [uv](https://docs.astral.sh/uv/getting-started/installation/) to manage its environment and dependencies. From the project folder:

```bash
uv sync
```

This creates a virtual environment in `.venv` with the locked dependencies, including the Jupyter kernel used by the notebook. To leave out the Jupyter kernel, use `uv sync --no-dev`.

To run the included example, which saves a report to the `output` folder and opens it if you're on Windows:

```bash
uv run similarpanda.py
```

If you don't use uv, you can install the module with pip instead:

```bash
pip install .
```

## Usage

### Creating a SimilarPanda Object

```python
from similarpanda import SimilarPanda

sp = SimilarPanda(new=df_new, old=df_old, key_column='ID')
sp.output_excel('differences_report.xlsx')
```

### Inputs

- `new`: DataFrame (latest version)
- `old`: DataFrame (previous version)
- `key_column` (optional): A common column for row matching; otherwise, rows are matched by position. Each key must be unique within each DataFrame, or a `ValueError` is raised.

### Returns

- A `SimilarPanda` object.
- Use `sp.output_excel('filename.xlsx')` to generate an Excel report.

## Helper Jupyter Notebook

A Jupyter Notebook interface (`similarpanda interface.ipynb`) is included, allowing users to:

- Load data from structured ("CTRL-T") tables in two Excel files.
- Load data from the clipboard.
- Generate a comparison report as a new Excel file.

## Example Output

![Example output](example.png)

## Development

Run the tests with:

```bash
uv run pytest
```

Changes in each version are listed in the [changelog](CHANGELOG.md).

## License

This project is licensed under the MIT License.

