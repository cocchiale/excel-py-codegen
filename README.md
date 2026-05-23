# excel-py-codegen

[![Tests](https://github.com/cocchiale/excel-py-codegen/actions/workflows/tests.yml/badge.svg)](https://github.com/cocchiale/excel-py-codegen/actions/workflows/tests.yml)

`excel-py-codegen` compiles a tested subset of Excel workbooks into plain
Python functions.

Given an `.xlsx` file, a set of input cells, and a set of output cells, the
generator analyzes the formula dependency graph and writes a Python module with
a `calculate_excel(input_values)` function.

This is useful when a spreadsheet contains business logic that should run in a
backend job, API, test suite, or reproducible calculation pipeline without
requiring Excel at runtime.

## What It Does

- Reads `.xlsx` workbooks with `openpyxl`.
- Tracks formula dependencies needed by selected output cells.
- Generates deterministic Python code for the selected calculation surface.
- Provides a small runtime layer for Excel-like functions such as `SUM`, `IF`,
  `IFERROR`, `VLOOKUP`, `INDEX`, `ROUND`, and text helpers.
- Tests workbook-level behavior by generating Python from real `.xlsx` files
  and comparing the calculated outputs.

## Quickstart

Install the project in editable mode:

```powershell
python -m pip install -e .[dev]
```

Run the example:

```powershell
python -m examples.run_example
```

Expected output:

```python
{'Quote': {'C1': 115, 'C2': 'high', 'C3': 25.3}}
```

## Usage

```python
from excel_py_codegen.codegen import generate_python_code

generate_python_code(
    excel_file="quote.xlsx",
    input_cells={"Quote": ["A1", "B1"]},
    output_cells={"Quote": ["C1", "C2", "C3"]},
    file_name="quote_generated.py",
)
```

The generated module exposes:

```python
from quote_generated import calculate_excel

result = calculate_excel({
    "Quote": {
        "A1": 80,
        "B1": 35,
    }
})
```

Result:

```python
{
    "Quote": {
        "C1": 115,
        "C2": "high",
        "C3": 25.3,
    }
}
```

## Supported Excel Subset

This project intentionally supports a limited Excel subset. It is not a full
Excel calculation engine.

See [docs/SUPPORTED_EXCEL.md](docs/SUPPORTED_EXCEL.md) for the current support
contract.

Executable workbook-level cases live in
[tests/workbook_cases.py](tests/workbook_cases.py). Add a case there before
moving a feature from partial to supported.

## Project Layout

```text
src/excel_py_codegen/          Generator package
src/excel_py_codegen/runtime/  Excel-like functions used by generated code
docs/                          Project contracts and design notes
tests/                         Unit and workbook-level tests
tests/fixtures/                Workbook fixtures used by tests
examples/                      Manual usage examples
examples/generated/            Example generated modules
```

## Development

Run the test suite:

```powershell
python -m pytest -q
```

The package name for installation is `excel-py-codegen`; the Python import name
is `excel_py_codegen`.

See [CONTRIBUTING.md](CONTRIBUTING.md) for contribution guidelines.

## Current Status

This is an early-stage project with a deliberately narrow contract. The safest
way to extend it is:

1. Add a workbook-level case in `tests/workbook_cases.py`.
2. Confirm the generated Python result matches the expected Excel behavior.
3. Move the feature from partial to supported in `docs/SUPPORTED_EXCEL.md`.

See [docs/ROADMAP.md](docs/ROADMAP.md) for planned improvements.

## License

MIT. See [LICENSE](LICENSE).
