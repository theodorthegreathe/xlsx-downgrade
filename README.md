# xlsx-downgrade

A VBA macro that rewrites formulas using functions introduced in Excel 2019 / Microsoft 365
(`IFS`, `SWITCH`, `MAXIFS`, `MINIFS`, `XLOOKUP`, ...) into equivalents that work in
**Excel 2010 / 2013 / 2016** and LibreOffice — with no add-in or runtime dependency.

> Status: early development — not usable yet.

## The problem

Newer Excel stores such functions with an `_xlfn.` prefix (e.g. `_xlfn.IFS(...)`).
Excel 2016 does not know them: the cell shows the last cached value until recalculation,
then `#NAME?`. Microsoft offers no fix for Excel 2016.

## Approach

The converter parses each formula and rewrites supported functions, for example:

| New function | Rewritten as |
|---|---|
| `IFS` | nested `IF`, ending with `NA()` |
| `SWITCH` | nested `IF` |
| `MAXIFS` / `MINIFS` (literal criteria) | `AGGREGATE(14/15, 6, ...)` |
| `XLOOKUP` (simple exact match) | `IFERROR(INDEX(..., MATCH(..., 0)), ...)` |

Cases that cannot be converted safely (criteria taken from cells, wildcards, search modes,
dynamic-array functions such as `FILTER`, `UNIQUE`, `LET`, `LAMBDA`, ...) are **left untouched
and reported**.

Safety features:

- always works on a copy of the workbook;
- dry-run mode;
- a report sheet listing every affected cell: old formula, new formula, or reason it was deferred.

## License

[MIT](LICENSE)
