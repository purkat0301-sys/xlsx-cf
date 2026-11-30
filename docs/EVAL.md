# How xlsx-cf was checked

The example workbooks are built by `scripts/make_examples.py` from a small zip/XML writer in `tests/xlsx_builder.py`. They are not files saved by Excel.

- `examples/clean.xlsx` has no conditional formatting. CI requires a report of zero rules.
- `examples/rules.xlsx` has two classic rules on `Orders`: `cellIs` / `greaterThan` / `100` on `A2:A20`, and `containsText` on `B2:B20` whose formula mentions `held`. The unit tests require those values, and CI diffs the full output.
- Encrypted packages are refused.

This is a structural read of the OOXML `conditionalFormatting` / `cfRule` elements. Excel's newer `x14:conditionalFormatting` extension is not read in 0.1.0.
