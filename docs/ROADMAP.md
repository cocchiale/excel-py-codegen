# Roadmap

`excel-py-codegen` is an early-stage project. The priority is a small, tested
Excel subset rather than broad but unreliable compatibility.

## Near Term

- Add clearer exceptions for unsupported workbook features.
- Improve generated code readability.
- Add a small CLI for generating Python from a workbook specification.
- Expand workbook-level tests for lookup/reference functions.
- Add tests for common real-world formula patterns.

## Formula Semantics

- Introduce an Excel-like error model instead of using `None` for many error
  cases.
- Improve text/number coercion, especially for `&` concatenation.
- Improve date and time behavior.
- Support more criteria syntax for `COUNTIF` and `SUMIF`.

## Workbook Features

- Investigate named ranges.
- Investigate quoted sheet names, for example `'Sales 2026'!A1`.
- Investigate structured table references.
- Improve handling of cross-sheet ranges and unions.

## Product Direction

- Decide whether the project should remain a library, add a CLI, or expose both.
- Collect a few representative workbook fixtures from real use cases.
- Add benchmarks for generation time and generated-code execution time.
