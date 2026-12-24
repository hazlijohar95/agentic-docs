# Where this engine comes from

This is a modified copy of [duke-sheets](https://github.com/guseggert/duke-sheets) (MIT, see `LICENSE`).

- Base: commit `76f1722e7e101528b31ec224c742a42b0ff57064`
- Plus the five patches that [react-xlsx](https://github.com/extend-hq/react-xlsx) applies to it (`patches/duke-sheets`, MIT)
- Merged with upstream commit `b4e7640`

Everything after that is ours. The main changes:

- Whole columns and rows (`B:B`, `3:3`), and one way to resolve and read references
- One set of rules each for array maths, lookups and criteria
- `LET`, `LAMBDA` and the functions that take one
- Names, spills and computed references take part in the calculation order
- `.xlsx` files store newer functions, array formulas, line breaks in names and formats that override a named style the way Excel does
- Links to other workbooks, references across sheets, data tables and table references work after opening a file
- `.xls` files: charts no longer overwrite cells, and names, arrays and shared formulas keep their references

`crates/duke-sheets/tests/fixtures/reference/google-sheets.tsv` holds answers read from Google Sheets.
Where Excel is documented to differ, the line says so.

Known differences from Excel:

- `FORECAST.ETS` ignores seasonality, so its result differs without an error
- `TREND` gives `#NUM!` when the known x values are constant or depend on each other
- `INDEX` on several columns with one number returns a row, where Excel gives `#REF!`
- The `SUMX2PY2` family returns 0 when there are no number pairs, where Excel gives `#DIV/0!`
- Unions such as `(A1,B2)` used in arithmetic, and `DATEVALUE` without a year, are not supported

`cargo run --release --example compare_saved -p duke-sheets -- <file>` recalculates a workbook and lists results that
differ from those saved in it.

Tests whose names start with `lo_`, and most of `duke-sheets-xlsx/tests/e2e`, need Docker with LibreOffice.
