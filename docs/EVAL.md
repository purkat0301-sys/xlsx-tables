# How xlsx-tables was checked

The example workbooks are built by `scripts/make_examples.py` from a small zip/XML writer in `tests/xlsx_builder.py`. They are not files saved by Excel.

- `examples/clean.xlsx` has no table part. CI requires a report of zero tables.
- `examples/tables.xlsx` has one table, `OrderLines` on `Orders`, range `A1:C5`, a totals row, and columns SKU, Qty and Amount. The unit tests require those values, and CI diffs the full output.
- Encrypted packages are refused.

This is a structural read of the OOXML `table` part, reached through the worksheet relationships. It is not a formula check.
