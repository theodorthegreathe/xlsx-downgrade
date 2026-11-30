# xlsx-downgrade

A VBA macro that rewrites formulas using functions introduced in Excel 2019 / Microsoft 365
(`IFS`, `CONCAT`, ...) into equivalents that work in **Excel 2010 / 2013 / 2016** and LibreOffice,
with no add-in or runtime dependency: the converted file is a normal workbook.

> Status: `IFS`, `SWITCH`, `CONCAT`, `TEXTJOIN`, `MAXIFS`, `MINIFS`, simple `XLOOKUP` and
> `XMATCH`, and `@` are converted, in cells, defined names, conditional formatting and data
> validation; other new functions are reported with an explanation.

## The problem

Newer Excel stores such functions with an `_xlfn.` prefix (e.g. `_xlfn.IFS(...)`).
Excel 2016 does not know them: the cell shows the last saved value until it recalculates,
then `#NAME?`. Microsoft offers no fix for Excel 2016.

## How to use it

Nothing needs to be installed. For each use, the macro is loaded into a temporary blank
workbook, which you close afterwards.

1. Download `xlsx-downgrade.bas` from the [Releases](../../releases) page.
2. Open the workbook you want to convert.
3. Create a new blank workbook (**Ctrl+N**). It only holds the macro for now, e.g. *Book1*.
4. Press **Alt+F11** to open the VBA editor. In the *Project* pane on the left, click
   **VBAProject (Book1)**, then **File → Import File...** and choose `xlsx-downgrade.bas`.
   Close the VBA editor.
5. Switch back to the workbook you want to convert (**View → Switch Windows**).
6. Press **Alt+F8**, choose **'Book1'!DowngradeActiveWorkbook** and click **Run**.
   (If it is not listed, set *Macros in* to *All Open Workbooks*.)
7. Answer the two questions:
   - **Yes - convert:** a copy `<name> (Excel 2016).xlsx` is created next to the original and
     converted. A **Downgrade report** sheet is added to the copy. The original is never changed.
   - **No - dry run:** nothing is changed; the report opens in a new workbook.
   - The second question offers to make the workbook independent of regional settings
     (see [below](#regional-settings-optional)).
8. Close *Book1* without saving. Nothing stays behind.

The report lists every affected cell, name and rule: original formula, new formula, or why it
was not converted.

If Excel does not let you run the macro, macros are probably disabled by your organisation's
policy; the tool cannot work then.

### Advanced: keep the macro available in every workbook

If you convert files often, you can store the macro in your **Personal Macro Workbook**
(`PERSONAL.XLSB`), a hidden workbook that Excel opens at every start.

1. If you have never used it, create it first: **View → Macros → Record Macro**, set
   *Store macro in* to **Personal Macro Workbook**, **OK**, then immediately
   **View → Macros → Stop Recording**.
2. In the VBA editor (**Alt+F11**), select **VBAProject (PERSONAL.XLSB)** and import
   `xlsx-downgrade.bas` as above. A module **XlsxDowngrade** appears.
3. When you close Excel, answer **Save** to the question about the Personal Macro Workbook.

The macro is then listed as **PERSONAL.XLSB!DowngradeActiveWorkbook** in **Alt+F8**. Optionally
add a button: **File → Options → Quick Access Toolbar → Choose commands from: Macros →
PERSONAL.XLSB!DowngradeActiveWorkbook → Add**.

**Updating:** in the VBA editor, right-click the module **XlsxDowngrade → Remove** (answer *No* to
exporting), then import the new `.bas` file.

## Regional settings (optional)

Some things in a workbook look different depending on the regional settings of the computer
that opens it:

- **Date formats in `TEXT()`** are stored as typed, in the letters of the author's language:
  `TEXT(A1,"ÅÅÅÅMMDD")` (Swedish) gives `20261113` in Sweden, but `pátek1113` on a Czech computer.
  They are rewritten as `YEAR(A1)&TEXT(MONTH(A1),"00")&TEXT(DAY(A1),"00")`, which works everywhere.
  The author's language is recognized from the letters (English `YMD`, Czech/Slovak/Polish `RMD`,
  Swedish/Norwegian/Danish `ÅMD`, German `JMT`, Dutch `JMD`, French `AMJ`, Spanish/Portuguese `AMD`,
  Italian `AMG`); a format that means different things in different languages (`tt:mm`) is
  reported instead. Month and weekday names (`MMMM`, `DDDD`) and 12-hour times are left as they are.
- **Decimal separators:** `SUBSTITUTE(FIXED(x,2,TRUE),".",".")` was meant to produce a decimal
  point, but only replaces the separator of the author's computer. It becomes
  `SUBSTITUTE(FIXED(x,2,TRUE),MID(1/2,2,1),".")`: `MID(1/2,2,1)` is the separator of whichever
  computer calculates it. The same intent written in ways that cannot be repaired automatically
  (`SUBSTITUTE(x&"",",",".")`, `SUBSTITUTE(TEXT(x,"0,00"),",",".")`, `FIXED` with thousands
  separators) is reported with a suggestion.
- **Cells in the system date format** (Excel's default for dates, shown as `13.11.2026`,
  `11/13/2026` or `2026-11-13` depending on the computer) get the fixed format `yyyy-mm-dd`.
  Custom formats such as `dd.mm.yyyy` are already the same everywhere and are not changed.

Not handled yet: number formats inside `TEXT()` such as `"0,00"` (whether `,` is a decimal or a
thousands separator depends on the author's language, which the file does not record).

## What is converted

| Function | Rewritten as | Not converted (reported instead) |
|---|---|---|
| `IFS(c1,v1,c2,v2,...)` | `IF(c1,v1,IF(c2,v2,NA()))`; a final `TRUE` condition becomes the plain value | odd number of arguments |
| `SWITCH(x,v1,r1,...,default)` | `IF(x=v1,r1,IF(...,default))`, `NA()` without default | `x` using `RAND`/`RANDBETWEEN` (it is repeated in each `IF`) |
| `CONCAT(a, A1:B2, ...)` | `a&A1&B1&A2&B2` (ranges expanded cell by cell, row by row, as CONCAT does) | whole columns/rows, ranges over 200 cells, table references, defined names, arguments that may return several values (e.g. `CONCAT(IF(A1:A9>0,B1:B9,""))`) |
| `TEXTJOIN(d,FALSE,A1:A3)` | `A1&d&A2&d&A3` | as for `CONCAT`; also a multi-cell delimiter |
| `TEXTJOIN(d,TRUE,A1:A3)` | `MID(IF(A1="","",d&A1)&IF(A2="","",d&A2)&...,LEN(d)+1,32767)` | as above; also `ignore_empty` taken from a cell |
| `MAXIFS(m,r,"Prague",s,">5")` | `IFERROR(AGGREGATE(14,6,m/(ISNUMBER(m)*(r="Prague")*ISNUMBER(s)*(s>5)),1),0)` | criteria from cells or calculated (`D1`, `">"&D1`), wildcards (`*`, `?`, `~`), dates written as text, text comparisons (`">b"`), ranges of different sizes |
| `MINIFS(...)` | the same with `AGGREGATE(15,...)` | as for `MAXIFS` |
| `XLOOKUP(x,B:B,C:C)` | `INDEX(C:C,MATCH(x,B:B,0))` | `match_mode` -1/1 (next smaller/larger), `search_mode` other than 1 (last-to-first, binary), ranges that are not a single row/column, of different sizes, calculated or defined names, a lookup value with several values (spilling) |
| `XLOOKUP(x,B:B,C:C,"none")` | `IF(ISNA(MATCH(x,B:B,0)),"none",INDEX(C:C,MATCH(x,B:B,0)))` | as above |
| `XMATCH(x,B:B)` | `MATCH(x,B:B,0)` | as for `XLOOKUP` |
| `@A1:A9` (stored as `SINGLE`) | `A1:A9` where Excel 2016 picks the single value the same way: outside any function, or a single cell | inside a function that accepts ranges (`SUM(@A1:A9)`), in array formulas |

Other new functions (`FILTER`, `UNIQUE`, `SORT`, `LET`, `LAMBDA`, `TEXTSPLIT`, ...) are reported
with the reason, e.g. *"FILTER: returns several values that spill into neighbouring cells;
Excel 2016 cannot spill, so this must be rebuilt by hand"*.

A cell is only changed when *all* new functions in it can be converted. Results longer than
8192 characters or nested deeper than 64 levels are reported instead of written.

Besides cells, the same conversions apply to formulas in **defined names** (named formulas such
as `Rate` = `=0.21`, used as `=A1*Rate`), **conditional formatting** rules and **data
validation** rules. Each rewritten rule is read back and compared with what was intended; if
Excel stored anything else, the original rule is restored and the case is reported.

Excel 2016 also keeps hidden names such as `_xlfn.IFS` for new functions it found in a file.
They are harmless (hidden, unused) and cannot be removed by a macro, so they stay.

**Array formulas** (Ctrl+Shift+Enter) are rewritten too. Excel's VBA accepts at most 255
characters for them, counted in the internal R1C1 form, which is longer than what you see.
Longer ones are entered as a placeholder name and then filled in with find-and-replace, in
pieces of at most 255 characters.

Approximations to be aware of:
- `MAXIFS`/`MINIFS`: error values in the ranges are skipped instead of returned; a numeric
  criterion such as `5` matches only numbers, not the text `"5"`. Whole-column ranges work,
  but are slower than in `MAXIFS`.
- `CONCAT`/`TEXTJOIN`: expanded ranges are fixed (see below).
- `XLOOKUP`/`XMATCH` exact match: `MATCH` treats `*`, `?` and `~` as wildcards. They are
  escaped in text written in the formula (`"a*"` -> `"a~*"`), but not in values that come
  from cells. `if_not_found` uses `IF(ISNA(...))` rather than `IFERROR`, so an error value in
  the found cell is still returned as `XLOOKUP` does, at the cost of a second `MATCH`.

Note: an expanded range is fixed. If rows are later inserted inside it, the new cells are
not included automatically (unlike the original `CONCAT(A1:A10)`).

## Roadmap

0. **MVP** *(done, 0.1)*: `IFS`, `CONCAT`, report sheet with statistics, dry run, works on a copy.
1. **Excel 2016 parity** *(done)*: `SWITCH`, `TEXTJOIN` (0.2); `MAXIFS`, `MINIFS`, array formulas
   over 255 characters (0.3).
   - Possible extension: criteria written as `">"&D1` (common with dates).
2. **Newer functions** *(done, 0.4)*: simple `XLOOKUP` and `XMATCH` -> `INDEX`/`MATCH`;
   `@` -> plain reference; everything else (`FILTER`, `UNIQUE`, `SORT`, `TEXTSPLIT`, ...)
   reported with an explanation.
   - Possible extensions: `LET` (replace each name by its value); `XLOOKUP` over defined
     names (their size would have to be read from the workbook).
   - *Regional settings* (0.5, optional): date formats in `TEXT()`, the decimal separator in
     `SUBSTITUTE(FIXED())`, cells in the system date format. Next: number formats in `TEXT()`
     with an explicit choice of the author's language.
3. **Coverage beyond cells** *(done, 0.6)*: formulas in defined names, conditional formatting
   and data validation. (Removing Excel's hidden `_xlfn.*` names is not possible from a macro.)
4. **Add-in packaging** *(low priority)*: an `.xlam` with its own ribbon button, as an
   alternative to the `.bas` (downloaded add-ins must be unblocked once; some IT policies block them).
5. **Excel 2007 target** *(last, feasible)*: a selectable target level. Mostly mechanical:
   - Excel 2010 "dotted" names -> legacy names (`STDEV.S` -> `STDEV`, `PERCENTILE.INC` -> `PERCENTILE`,
     `RANK.EQ` -> `RANK`, `NORM.DIST` -> `NORMDIST`, ...).
   - Excel 2013 functions with formula equivalents: `IFNA(x,y)` -> `IF(ISNA(x),y,x)`, `XOR`, `DAYS`,
     `ISOWEEKNUM`, `CEILING.MATH`/`FLOOR.MATH` (common cases), `BITAND`, ...
   - `AGGREGATE` does not exist in 2007, so `MAXIFS`/`MINIFS` would need `MAX(IF(...))` array
     formulas instead.
   - Reported, not converted: `NETWORKDAYS.INTL`/`WORKDAY.INTL` with custom weekends, `FORMULATEXT`,
     `SHEET`/`SHEETS`, web functions. File features (slicers, sparklines, new chart types) are out of scope.

## Development

The VBA source lives in [`src/`](src) as plain-text `.bas` modules.

```powershell
powershell -ExecutionPolicy Bypass -File build\build.ps1 -Test -EnableVbaAccess
```

- merges the converter modules into the release file `dist\xlsx-downgrade.bas` (without tests),
- builds `dist\xlsx-downgrade.xlsm` from that file plus `Tests.bas`,
- runs the unit tests and an end-to-end conversion of a generated sample workbook in the
  installed Excel. The release file is therefore exactly the tested code. `-EnableVbaAccess`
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
