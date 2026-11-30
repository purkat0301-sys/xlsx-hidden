# How xlsx-hidden was checked

The example workbooks are built by `scripts/make_examples.py` from a small zip/XML writer in `tests/xlsx_builder.py`. They are not files saved by Excel.

- `examples/clean.xlsx` has one visible sheet, no hidden rows, columns or names. CI requires a clean report.
- `examples/messy.xlsx` has a hidden sheet (`HiddenBudget`), a very hidden sheet (`Notes`), a hidden row, a hidden column, a hidden defined name, and a row inside an AutoFilter range marked hidden (reported as `filter-hidden`). CI diffs the full output. `--ignore-filter` drops only that last row.
- Encrypted packages are refused (unit-tested only if a fixture is added later; 0.1.0 raises on an `EncryptedPackage` part).
- This is a structural read of the OOXML. It does not open Excel or LibreOffice.

Not compared against a third-party corpus in 0.1.0.
