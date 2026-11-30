# xlsx-downgrade

A VBA macro that rewrites formulas using functions introduced in Excel 2019 / Microsoft 365
(`IFS`, `CONCAT`, ...) into equivalents that work in **Excel 2010 / 2013 / 2016** and LibreOffice,
with no add-in or runtime dependency: the converted file is a normal workbook.

> Status: **MVP** - `IFS` and `CONCAT` are converted; other new functions are reported.

## The problem

Newer Excel stores such functions with an `_xlfn.` prefix (e.g. `_xlfn.IFS(...)`).
Excel 2016 does not know them: the cell shows the last saved value until it recalculates,
then `#NAME?`. Microsoft offers no fix for Excel 2016.

## Usage

1. Download `xlsx-downgrade.xlsm` from the [Releases](../../releases) page (or build it, see below)
   and open it in Excel; allow macros.
2. Open the workbook you want to convert and make it the active window.
3. Press **Alt+F8**, choose **DowngradeActiveWorkbook**, **Run**.
4. Choose:
   - **Yes - convert:** a copy `<name> (Excel 2016).xlsx` is created next to the original and
     converted. A **Downgrade report** sheet is added to the copy. The original is never changed.
   - **No - dry run:** nothing is changed; the report opens in a new workbook.

The report lists every affected cell: original formula, new formula, or why it was not converted.

## What is converted

| Function | Rewritten as | Not converted (reported instead) |
|---|---|---|
| `IFS(c1,v1,c2,v2,...)` | `IF(c1,v1,IF(c2,v2,NA()))`; a final `TRUE` condition becomes the plain value | odd number of arguments |
| `CONCAT(a, A1:B2, ...)` | `a&A1&B1&A2&B2` (ranges expanded cell by cell, row by row, as CONCAT does) | whole columns/rows, ranges over 200 cells, table references, defined names, arguments that may return several values (e.g. `CONCAT(IF(A1:A9>0,B1:B9,""))`) |

A cell is only changed when *all* new functions in it can be converted. Results longer than
8192 characters, nested deeper than 64 levels, or array formulas longer than 255 characters
are reported instead of written.

Note: an expanded range is fixed. If rows are later inserted inside it, the new cells are
not included automatically (unlike the original `CONCAT(A1:A10)`).

## Roadmap

0. **MVP** *(done)*: `IFS`, `CONCAT`, report sheet with statistics, dry run, works on a copy.
1. **Excel 2016 parity**: `SWITCH`, `TEXTJOIN`, `MAXIFS`, `MINIFS`.
   - `TEXTJOIN` with expandable ranges needs no UDF, e.g.
     `TEXTJOIN(",",TRUE,A1:A3)` -> `MID(IF(A1="","",","&A1)&IF(A2="","",","&A2)&IF(A3="","",","&A3),2,32767)`.
   - `MAXIFS`/`MINIFS` with literal criteria -> `AGGREGATE(14/15,6,range/((crit_range="x")*...),1)`;
     criteria from cells or with wildcards are reported.
   - Array formulas over 255 characters (write a short placeholder, then `Range.Replace` the pieces in).
2. **Newer functions**: simple `XLOOKUP` (exact match, single column) ->
   `IFERROR(INDEX(...,MATCH(...,0)),if_not_found)`; exact-match `XMATCH` -> `MATCH(...,0)`;
   `SINGLE` / `@` -> plain reference. Everything else (`LET`, `FILTER`, `UNIQUE`, `SORT`,
   `TEXTSPLIT`, ...) stays reported with an explanation.
3. **Coverage beyond cells**: formulas in defined names, conditional formatting and data
   validation; removing the hidden `_xlfn.*` names Excel 2016 leaves behind.

## Development

The VBA source lives in [`src/`](src) as plain-text `.bas` modules; the `.xlsm` is a build output.

```powershell
powershell -ExecutionPolicy Bypass -File build\build.ps1 -Test -EnableVbaAccess
```

builds `dist\xlsx-downgrade.xlsm`, runs the unit tests (`Tests.bas`) and an end-to-end
conversion of a generated sample workbook in the installed Excel. `-EnableVbaAccess`
temporarily enables *Trust access to the VBA project object model* (needed to import modules)
and restores the previous setting afterwards.

| Module | Purpose |
|---|---|
| `FormulaLexer.bas` | Splits a formula into tokens (strings, quoted sheet names, table references, ...) |
| `A1Ref.bas` | Parses and expands A1 references |
| `FormulaRewriter.bas` | The rewrite rules; pure text in, text out |
| `Downgrade.bas` | Entry macro: copy, scan cells, write formulas, report |
| `Tests.bas` | Unit tests (`RunAllTestsAndShow`) |

## License

[MIT](LICENSE)
