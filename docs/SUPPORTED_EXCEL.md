# Supported Excel Subset

This project intentionally supports a limited Excel subset.

The goal is not to emulate the full Excel calculation engine. The goal is to
compile known, testable workbook patterns into deterministic Python code.

## Support Levels

Each Excel feature belongs to one of these levels:

- **Supported**: expected to work and should be covered by workbook tests.
- **Partial**: implemented in some form, but semantics may differ from Excel or
  coverage is incomplete.
- **Unsupported**: not part of the current contract. Workbooks using these
  features should fail clearly or be treated as out of scope.

## Workbook Shape

Supported:

- `.xlsx` workbooks readable by `openpyxl`.
- Explicit input cells provided by sheet name and cell address.
- Explicit output cells provided by sheet name and cell address.
- Formula dependencies reachable from the selected output cells.
- Static numeric, string, boolean, date-like, and empty referenced cells.
- Multiple worksheets with simple sheet names.

Partial:

- Cross-sheet references with simple sheet names, for example `Sheet2!A1`.
- Missing referenced cells, currently treated as `None`.
- Absolute references such as `$A$1`, normalized to `A1`.

Unsupported:

- External workbook links.
- Excel tables and structured references, for example `Table1[Amount]`.
- Named ranges.
- Pivot tables.
- Charts, formatting, macros, VBA, Power Query, data validation, conditional
  formatting, and other non-formula workbook features.
- Workbook calculation settings and iterative calculations.

## Cell References

Supported:

- Single-cell references, for example `A1`.
- Absolute single-cell references, for example `$A$1`.
- Rectangular ranges, for example `A1:B10`.
- Range expansion for functions that accept flat or nested values, such as
  `SUM(A1:B10)`.
- 2D rectangular ranges for basic lookup/reference functions, for example
  `VLOOKUP(C1,A2:B4,2,TRUE)` and `INDEX(A2:B4,2,2)`.

Partial:

- Cross-sheet ranges, for example `Sheet2!A1:B10`.
- Intersections, for example `A1:A10 A5:B5`.
- Unions are represented internally, but need more workbook-level coverage.

Unsupported:

- Quoted sheet names, for example `'Sales 2026'!A1`.
- 3D references, for example `Sheet1:Sheet3!A1`.
- Whole-row and whole-column references, for example `A:A` or `1:1`.
- Dynamic array spill references, for example `A1#`.
- R1C1 notation.

## Formula Syntax

Supported:

- Numeric literals.
- String literals.
- Boolean literals `TRUE` and `FALSE`.
- Parentheses.
- Arithmetic operators: `+`, `-`, `*`, `/`, `^`.
- Comparison operators: `=`, `<>`, `<`, `<=`, `>`, `>=`.
- String concatenation with `&` for text operands.
- Percent postfix operator, for example `10%`.
- Localized argument separators such as `;`.

Partial:

- Array constants are translated to NumPy-style arrays, but generated imports
  and array semantics need dedicated tests before this is considered supported.
- Excel-style implicit coercion for text concatenation, for example
  `"value: " & 10`, is not consistently implemented yet.

Unsupported:

- Excel error literals as values, for example `#N/A` or `#DIV/0!`.
- Implicit intersection semantics beyond simple cases.
- Locale-specific function names.
- Formula names introduced by add-ins or custom functions.

## Function Support

Supported and covered by workbook tests:

- Aggregation: `SUM`, `AVERAGE`, `MAX`, `MIN`, `COUNT`
- Logic: `IF`, `IFERROR`, `AND`, `OR`, `NOT`
- Text: `LEN`, `CONCAT`, `CONCATENATE`, `LEFT`, `RIGHT`, `MID`
- Math: `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `TRUNC`, `MOD`, `POWER`, `SQRT`
- Lookup/reference: `VLOOKUP`, `INDEX` for basic 2D rectangular ranges

Partial:

- Error detection: `ISERROR`
- Conditional aggregation: `COUNTIF`, `SUMIF`
- Lookup/reference: `HLOOKUP`, `MATCH`; `VLOOKUP` and `INDEX` beyond basic
  exact rectangular-range cases
- Dates: `NOW`, `TODAY`, `EDATE`
- Text formatting/search: `TEXT`, `FIND`, `SEARCH`, `REPLACE`,
  `SUBSTITUTE`, `PROPER`, `UPPER`, `LOWER`
- Info: `ISNUMBER`, `ISBLANK`
- Statistics: `RANK`

Important note:

- `NOW` and `TODAY` are volatile and depend on runtime execution time.

Unsupported:

- Any Excel function not listed above.
- Custom workbook functions.
- Add-in functions.

## Generated Python Contract

Supported:

- The generated module exposes `calculate_excel(input_values)`.
- `input_values` is a nested dictionary:

```python
{
    "Sheet1": {
        "A1": 10,
        "B1": 20,
    }
}
```

- The return value is a nested dictionary containing the requested output cells:

```python
{
    "Sheet1": {
        "C1": 30,
    }
}
```

Partial:

- Generated modules import runtime helpers from
  `excel_py_codegen.runtime.xl_functions`, so the package must be importable
  when running generated code.

Unsupported:

- Returning Excel-native error objects.
- Preserving Excel formatting or cell metadata.
- Recalculating formulas outside the dependency graph of requested outputs.

## Compatibility Policy

Before moving a feature from **Partial** to **Supported**, add workbook-level
tests that compare:

- Excel input values.
- Expected output values, captured from Excel or an accepted fixture.
- Output produced by generated Python.

If a workbook uses unsupported features, the preferred behavior is a clear
exception during generation rather than silently producing incorrect Python.
