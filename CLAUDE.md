# CLAUDE.md

html-sheets is a Python library and CLI that converts HTML tables to Excel (`.xlsx`) files. It is installed and run as `html-sheets` and imported as `html_sheets` (Python names cannot contain hyphens).

## Commands

Use the project venv at `.venv` (Windows: `.venv\Scripts\python.exe`).

```bash
pip install -e ".[dev]"                    # editable install + pytest
pytest                                     # run all tests (tests/test_html_sheets.py)
pytest -k merged                           # run tests matching a name
html-sheets examples/sample.html --list    # try the CLI
python -m html_sheets examples/sample.html -o out.xlsx
python examples/basic_usage.py
```

## Layout

- `src/html_sheets/parser.py`: HTML to `Table`/`Cell` objects using only the standard library's `html.parser`. `_Parser` keeps a stack of `_TableBuilder`s, so nested tables are parsed as separate tables. It tolerates missing closing tags. Cells get `bg_color`/`color` from inline `style`, inherited table -> section -> row -> cell.
- `src/html_sheets/styles.py`: parses CSS colours from `style` attributes into `"RRGGBB"`.
- `src/html_sheets/converter.py`:
  - `load_html()` reads a string, path, URL, bytes or file object.
  - `convert_value()` turns cell text into a number plus an Excel number format.
  - `read_tables()` filters tables by index or match.
  - `HtmlToExcel` writes worksheets: merged cells from colspan/rowspan, header styling, borders, column widths, frozen header, hyperlinks.
  - `html_to_excel()` is the one-call wrapper.
- `src/html_sheets/cli.py`: argparse CLI, `main(argv) -> int`. It is the entry point for both the `html-sheets` command and `python -m html_sheets` (`__main__.py`).
- `src/html_sheets/__init__.py`: public API (`__all__`) and `__version__`.

## Conventions

- **Python 3.8+.** Every module starts with `from __future__ import annotations`, which makes `list[str]` and `X | None` hints safe on 3.8. Keep it in new modules, and don't use other 3.9+ features such as `match` statements.
- **Single runtime dependency: openpyxl.** Don't add others. The parser must stay standard-library only.
- **No built-in colours.** Fills and font colours come only from the HTML's inline styles; don't add default colours.
- **The version lives in two places**, `pyproject.toml` and `__version__` in `src/html_sheets/__init__.py`. Update both together.
- **Releases:** publishing a GitHub release runs `.github/workflows/publish.yml`, which tests, builds and uploads to PyPI via trusted publishing (no token). PyPI rejects a version that was already uploaded, so bump the version first.
- **Public API changes** need `__all__` and the README updated with them.
- **Tests write workbooks to `io.BytesIO`** and read them back with `openpyxl.load_workbook` (see the `wb_from` helper). Don't write `.xlsx` files to disk. `*.xlsx` is gitignored.
