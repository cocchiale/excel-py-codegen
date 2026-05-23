# Contributing

Thanks for taking a look at `excel-py-codegen`.

This project intentionally supports a limited Excel subset. The safest way to
extend it is to add an executable workbook-level case first, then update the
implementation and documentation.

## Development Setup

```powershell
python -m pip install -e .[dev]
python -m pytest -q
```

## Adding Excel Support

Before moving a feature to supported:

1. Add a workbook case in `tests/workbook_cases.py`.
2. Confirm the generated Python output matches the expected Excel behavior.
3. Update `docs/SUPPORTED_EXCEL.md`.
4. Run the full test suite.

For unsupported Excel features, prefer a clear generation-time exception over
silently generating incorrect Python.

## Code Style

- Keep changes small and focused.
- Prefer existing parser/runtime patterns before introducing new abstractions.
- Add comments only where the behavior is not obvious.
